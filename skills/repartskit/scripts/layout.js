// SPDX-License-Identifier: MIT
// Image-backed layout. Each conversion owns its canvases and analysis caches.
// Settings are represented by local controls so the layout never edits the host DOM.
(function(root,factory){
  if(typeof module==='object'&&module.exports)module.exports=factory(require('./office.js'));
  else root.RePartsLayout=factory(root.RePartsOffice);
})(globalThis,function(createWriters){
'use strict';
const need=(value,message)=>{if(!value)throw new Error(message);};
function box(rect,image){
  need(rect.length===4&&rect.every(Number.isFinite)&&rect[0]>=0&&rect[1]>=0&&rect[2]>0&&rect[3]>0&&rect[0]+rect[2]<=image.width&&rect[1]+rect[3]<=image.height,'Invalid box');
  return rect;
}
function setting(tag,props={},children=[]){
  const listeners=new Map();
  return {tag,style:{},value:'',children:[...children],textContent:props.text||'',...props,
    append(...nodes){this.children.push(...nodes);},
    replaceChildren(...nodes){this.children=nodes;},
    addEventListener(k,fn){listeners.set(k,fn);},
    setAttribute(k,v){this[k]=v;},removeAttribute(k){delete this[k];},
    click(){if(!this.disabled)return listeners.get('click')?.({target:this});},
    get lastElementChild(){return this.children.at(-1);},
    querySelectorAll(){return [];},focus(){}};
}
return async function layout(image,regions,options,raster){
  const {canvas,bitmap}=raster;
  const font='Yu Gothic',measure=canvas(1,1).getContext('2d');
  const {primitives,shapeTypes,cyclePath,dashPatterns,styledLines,gridOwners,gridVisit,gridRich,gridLayout,gridParagraphs,gridPadding,gridPages,gridSegments,nativeDeck,nativeWord,exportSheets}=createWriters(measure,font);
  const E=(tag,props,children)=>tag==='canvas'?canvas(props.width,props.height):setting(tag,props,children);
  const btn=(id,text,fn)=>{const b=E('button',{id,text});b.addEventListener('click',fn);return b;};
  const state={image,bound:true,regions};
  const height=Math.round(960*image.height/image.width),scale=960/image.width;
  need(height>=96&&height<=5376,'Unsupported page aspect ratio');
  const source=canvas(image.width,image.height),base=canvas(image.width,image.height);
  const view=canvas(960,height),clean=null,notice={},report={},sourceToggle=setting('select',{value:'0'});
  const busy=false,mode={value:'text'},exchange=null;
  let warnings=[],items=[],serial=0,selected=null,drag=null;
  const paint=()=>refresh(),showRows=()=>{},controls=()=>{};
  function sheetMode(){return ['xlsx','xlsxText','csv'].includes(outputFormat.value);}
  const area=r=>r.rect[2]*r.rect[3];
  const contains=(p,c)=>{
    const [x,y,w,h]=p.rect,[a,b,u,v]=c.rect,t=Math.min(w,h)*.025;
    return p!==c&&(c.kind!=='shape'||area(p)>area(c))&&a>=x-t&&b>=y-t&&a+u<=x+w+t&&b+v<=y+h+t;
  };
  function enclosing(list,r){return list.filter(p=>p.kind==='shape'&&!isFrame(p)&&contains(p,r)).sort((a,b)=>area(a)-area(b))[0];}
  // Source pixels. Estimate an outer arc from several scan lines at each
  // corner. Opposite edges and at least two corners must agree before auto-applying.
  const radiusLimit=r=>Math.min(r.rect[2],r.rect[3])/2;
  function radiusOf(r){return Math.max(0,Math.min(radiusLimit(r),r.radius??radiusLimit(r)/3));}
  function guessRadius(r){
    if(!source)return null;
    const [x,y,w,h]=r.rect,limit=radiusLimit(r);
    if(limit<5)return null;
    const results=[],context=ctx(source);
    const n=Math.ceil(limit),m=Math.min(n,300),s=n/m;
    for(const dx of [0,1])for(const dy of [0,1]){
      const x0=dx?x+w-n:x,y0=dy?y+h-n:y;
      let pixels;
      if(m<n){
        const c=ctx(canvas(m,m));c.drawImage(source,x0,y0,n,n,0,0,m,m);pixels=c.getImageData(0,0,m,m).data;
      }else pixels=context.getImageData(x0,y0,n,n).data;
      const index=(a,b)=>4*((dy?m-1-b:b)*m+(dx?m-1-a:a));
      const j=index(0,0);
      function edge(a,b){
        const i=index(a,b);
        return Math.max(Math.abs(pixels[i]-pixels[j]),Math.abs(pixels[i+1]-pixels[j+1]),Math.abs(pixels[i+2]-pixels[j+2]))>=18;
      }
      const xs=[],ys=[];
      for(let k=0;k<m;k++){
        let i=0,l=0;
        while(i<m&&!edge(i,k))i++;
        while(l<m&&!edge(k,l))l++;
        xs.push(i);ys.push(l);
      }
      const tail=Math.min(m,Math.max(3,Math.round(m*.12)));
      const base=a=>a.slice(-tail).sort((u,v)=>u-v)[Math.floor(tail/2)];
      const ox=base(xs),oy=base(ys);
      if(Math.max(ox,oy)>Math.max(2,m*.13))continue;
      const values=[];
      for(let k=0;k<m;k++){
        for(const [a,b] of [[xs[k]-ox,k-oy+.5],[ys[k]-oy,k-ox+.5]]){
          if(a<1||b<=0||a>=m||a+b>m*1.1)continue;
          const rad=a+b+Math.sqrt(2*a*b);
          if(rad<=m*1.14)values.push(rad);
        }
      }
      if(values.length<2)continue;
      values.sort((a,b)=>a-b);
      const mid=values[Math.floor(values.length/2)];
      if(values.filter(v=>Math.abs(v-mid)<=Math.max(1.8,mid*.14)).length>=values.length*.63)results.push(mid*s);
    }
    results.sort((a,b)=>a-b);
    const mid=results[Math.floor(results.length/2)];
    if(results.filter(a=>Math.abs(a-mid)<=Math.max(2,mid*.17)).length<2)return null;
    return Math.min(limit,Math.round(mid));
  }
  function radiusControls(r,redraw){
    const slider=E('input',{type:'range',min:0,max:radiusLimit(r),step:.5,title:'角丸の半径',id:'radiusRange'+r.id});
    const value=E('input',{type:'number',min:0,max:radiusLimit(r),step:.5,title:'角丸の半径（元画像px）',id:'radius'+r.id});
    const hint=E('small',{}),auto=E('button',{type:'button',text:'画像から推定',id:'radiusAuto'+r.id});
    const group=E('div',{className:'lp-actions line'},[E('label',{text:'半径 R（px）'},[value]),slider,auto,hint]);
    if(slider.style){slider.style.width='98px';slider.style.padding='0';value.style.width='68px';}
    function sync(){
      group.hidden=r.preset!=='roundRect';
      if(group.hidden)return;
      slider.max=value.max=String(radiusLimit(r));
      slider.value=value.value=String(Math.round(radiusOf(r)*10)/10);
      hint.textContent=r.radiusSource||'標準';
    }
    for(const n of [slider,value]){
      n.addEventListener('input',()=>{
        if(n.value===''||!Number.isFinite(+n.value))return;
        r.radius=Math.min(radiusLimit(r),Math.max(0,+n.value));r.radiusSource='手動';
        if(n===value){slider.value=String(r.radius);hint.textContent='手動';}else sync();
        redraw();
      });
      n.addEventListener('change',sync);
    }
    auto.addEventListener('click',()=>{
      const a=guessRadius(r);
      if(a==null){hint.textContent='推定できないため現在値を維持';return;}
      r.radius=a;r.radiusSource='画像から推定';sync();redraw();
    });
    sync();return {group,sync};
  }
  // Colour spans are sorted, disjoint half-open UTF-16 ranges. Newer
  // formatting overrides only the selected portion of an earlier span.
  function formatRange(spans,a,b,color,bold){
    const next=[];
    for(const [l,u,c,boldPart] of spans||[]){
      if(u<=a||l>=b)next.push([l,u,c,boldPart]);
      else {if(l<a)next.push([l,a,c,boldPart]);if(b<u)next.push([b,u,c,boldPart]);}
    }
    if(color&&/^#[0-9a-f]{6}$/i.test(color)&&b>a)next.push([a,b,color,bold]);
    const result=[];
    for(const x of next.sort((a,b)=>a[0]-b[0])){
      const prev=result.at(-1);
      if(prev&&prev[1]===x[0]&&prev[2]===x[2]&&prev[3]===x[3])prev[1]=x[1];
      else result.push(x);
    }
    return result;
  }
  function editedSpans(before,after,spans){
    if(!spans?.length||before===after)return spans||[];
    let i=0,j=0;
    while(i<before.length&&i<after.length&&before[i]===after[i])i++;
    while(j<before.length-i&&j<after.length-i&&before.at(-1-j)===after.at(-1-j))j++;
    if(i>0&&/[\uD800-\uDBFF]/.test(before[i-1]))i--;
    if(j>0&&/[\uDC00-\uDFFF]/.test(before.at(-j)))j--;
    const oldEnd=before.length-j,diff=after.length-before.length;
    const result=[];
    for(let [l,u,c,boldPart] of spans){
      if(u<=i)result.push([l,u,c,boldPart]);
      else if(l>=oldEnd)result.push([l+diff,u+diff,c,boldPart]);
      else if(l<=i&&u>=oldEnd){if(u+diff>l)result.push([l,u+diff,c,boldPart]);}
      else if(l<i)result.push([l,i,c,boldPart]);
      else if(u>oldEnd)result.push([oldEnd+diff,u+diff,c,boldPart]);
    }
    return result;
  }
  function drawRich(g,r,ink,pos,base,spacing,max=Infinity){
    const align=g.textAlign,baseFont=g.font,face=b=>b&&!baseFont.startsWith('bold ')?'bold '+baseFont:baseFont;
    styledLines(r.text,r.spans,ink,r.markers).forEach((seq,i)=>{
      const y=base+i*spacing;
      if(seq.length===1&&!seq[0][3]){
        g.font=face(seq[0][2]);g.fillStyle=seq[0][1];if(Number.isFinite(max))g.fillText(seq[0][0],pos,y,max);else g.fillText(seq[0][0],pos,y);
        return;
      }
      const widths=seq.map(([s,,b])=>{g.font=face(b);return g.measureText(s).width;}),total=widths.reduce((a,b)=>a+b,0);
      const ratio=Math.min(1,max/Math.max(.01,total));
      let x=pos-(align==='center'?.5:align==='right'?1:0)*total*ratio;
      g.save();g.textAlign='left';
      seq.forEach(([s,c,b,marker],j)=>{
        if(marker){g.fillStyle=marker;g.fillRect(x,y-spacing*.46,widths[j]*ratio,spacing*.92);}
        g.font=face(b);g.fillStyle=c;g.fillText(s,x,y,Math.max(.01,widths[j]*ratio));x+=widths[j]*ratio;});
      g.restore();
    });
  }
  function colorTools(id,input,get,apply,getMarks,setMarks){
    const marker=E('input',{type:'color',value:'#ffef75',title:'蛍光ペンの色',id:'markerInk'+id});
    const n=E('input',{type:'color',value:'#d71920',title:'選択文字の色',id:'partialInk'+id});
    const msg=E('small',{role:'status'});
    const button=(key,text,fn)=>{const b=E('button',{type:'button',id:key+id,text});b.addEventListener('click',fn);return b;};
    const fields=E('div',{className:'lp-actions line gt-row'},[n,
      button('partialApply','選択部分に適用',()=>set(n.value)),button('partialClear','部分色を解除',()=>set('')),msg]);
    if(getMarks)fields.append(E('details',{},[E('summary',{text:'蛍光ペン'}),E('div',{className:'lp-actions line gt-row'},[marker,
      button('markerApply','選択部分に引く',()=>set(marker.value,true)),button('markerClear','蛍光ペンを解除',()=>set('',true))]) ]));
    function sync(){
      const spans=get()||[];
      msg.textContent=spans.length?'部分色 '+spans.length+' か所':'文字を選択して適用';
      if(getMarks?.()?.length)msg.textContent+=' ／ 蛍光ペン '+getMarks().length+' か所';
      msg.title=spans.map(([a,b,c])=>input.value.slice(a,b)+' '+c).join(' ／ ');
    }
    function set(color,mark=false){
      let a=input.selectionStart||0,b=input.selectionEnd||0;
      if(a===b&&color){msg.textContent='先に対象の文字を選択してください';return;}
      if(a===b){a=0;b=input.value.length;}
      if(a&&/[\uD800-\uDBFF]/.test(input.value[a-1]))a--;
      if(/[\uD800-\uDBFF]/.test(input.value[b-1]))b++;
      if(mark)setMarks(formatRange(getMarks(),a,b,color));
      else apply(formatRange(get(),a,b,color));
      sync();
    }
    sync();return {fields,sync};
  }
  function applyEmphasis(item,marks){
    item.spans=[];item.markers=[];
    for(const [word,c,n=1,bold,marker] of marks||[]){
      let at=-1;
      for(let k=0;k<n;k++){at=item.text.indexOf(word,at<0?0:at+word.length);if(at<0)break;}
      if(at<0){item.missed=true;continue;}
      item.spans=formatRange(item.spans,at,at+word.length,c,bold);
      if(marker)item.markers=formatRange(item.markers,at,at+word.length,marker);
    }
  }
  // Older readers sometimes return the entire sentence and a duplicate
  // coloured word. Use both identity and location, never geometry alone.
  // Evaluate only sufficiently clear dark/red lines. A highlight behind
  // text (e.g. a yellow marker) is not treated as red ink.
  function detectRed(r){
    const [x,y,w,h]=r.rect;
    if(r.reused||r.replaced||r.emphasis||r.text.includes('\n')||r.text.length<4||h<9||w*h>1600000||w<h*2.5||!/^#[0-9a-f]{6}$/i.test(r.ink))return;
    const rgb=r.ink.slice(1).match(/../g).map(v=>parseInt(v,16));
    if(Math.max(...rgb)>105&&!(rgb[0]>135&&rgb[0]-rgb[1]>65))return;
    const data=ctx(source).getImageData(x,y,w,h).data,red=new Uint32Array(w),dark=new Uint32Array(w),inks=[];
    let lo=w,hi=-1,rt=0,dt=0;
    for(let j=Math.floor(.09*h);j<h-Math.floor(.09*h);j++)for(let i=0;i<w;i++){
      const k=(j*w+i)*4,a=data[k],b=data[k+1],c=data[k+2];
      if(a>120&&a-b>75&&a-c>39&&b<113&&c<168){
        red[i]++;rt++;
        if(inks.length<3000)inks.push([a,b,c]);
      }else if(Math.max(a,b,c)<116&&Math.max(a,b,c)-Math.min(a,b,c)<65){dark[i]++;dt++;}
      else continue;
      lo=Math.min(lo,i);hi=Math.max(hi,i);
    }
    if(rt<Math.max(12,h*.65)||dt<Math.max(12,h*.65)||hi-lo<w*.6||rt+dt>w*h*.43)return;
    const chars=Array.from(r.text),marks=[];
    measure.font='32px "'+font+'","Noto Sans CJK JP",sans-serif';
    const widths=chars.map(c=>measure.measureText(c).width);
    if(/[。．、]$/.test(r.text))widths[widths.length-1]*=.48;
    const total=widths.reduce((a,b)=>a+b,0);
    if(!total||total/32*h/(hi-lo+1)>2.15||total/32*h/(hi-lo+1)<.65)return;
    let pos=lo,off=0,reds=0,blacks=0;
    for(let k=0;k<chars.length;k++){
      const delta=widths[k]*(hi-lo+1)/total;
      let a=0,b=0;
      for(let i=Math.round(pos+.12*delta);i<Math.round(pos+.88*delta)&&i<w;i++){a+=red[i];b+=dark[i];}
      let v=a>=Math.max(3,h*.2)&&a>1.4*b?1:b>=Math.max(3,h*.2)&&b>2*a?-1:0;
      if(v>0)reds++;if(v<0)blacks++;
      marks.push({off,v});pos+=delta;off+=chars[k].length;
    }
    if(!blacks||!reds||!r.combined&&(reds<2||blacks<2)||reds+blacks<chars.length*.64)return;
    if(!r.combined&&r.spans?.length)return;
    const ink=r.spans?.find(([, ,c])=>/^#[cdfe][0-9a-f][0-6]/i.test(c))?.[2]||(rgb[0]>135?r.ink:hex(dominant(inks)));
    const spans=[];
    for(let i=0;i<marks.length;i++){
      if(marks[i].v<=0)continue;
      let j=i+1;
      while(j<marks.length&&(marks[j].v>0||marks[j].v===0&&(marks[j+1]?.v>0||marks[j+1]?.v===0&&marks[j+2]?.v>0)))j++;
      if(j-i>1||r.combined)spans.push([marks[i].off,marks[j]?.off??off,ink,true]);
      i=j-1;
    }
    if(!spans.length)return;
    if(r.combined&&!r.ambiguous){
      for(let i=0;i<spans.length;i++){
        const [a,b]=spans[i];
        const exact=r.spans.filter(([l,u])=>Math.abs(l-a)<=1&&Math.abs(u-b)<=1);
        if(exact.length===1)spans[i]=exact[0];
      }
    }
    if(rgb[0]>135)r.ink='#171717';
    r.spans=spans;r.fromPixels=true;
  }

  function mergeEmphasis(parts){
    const texts=parts.filter(p=>p.kind==='text'&&p.text.trim()&&p.recognized&&!p.vertical&&!p.replaced&&!p.noMerge);
    const width=s=>measure.measureText(s).width;
    // A text match alone is insufficient. Require one parent, one occurrence,
    // two-dimensional overlap and compatible line height. Do not chain matches.
    for(const part of texts.slice().sort((a,b)=>b.text.length-a.text.length||b.rect[2]-a.rect[2])){
      if(part.fs?.length||part.ff?.length||part.paras?.length||part.mergedBy||part.combined||part.text.includes('\n')||part.emphasis||part.spans?.length)continue;
      const [x,y,w,h]=part.rect,word=part.text.trim(),choices=[];
      if(word.length<2||word.includes('□')||part.instruction||part.uncertain)continue;
      for(const p of texts){
        if(p.mergedBy||p===part||p.uncertain||p.instruction||p.text.length<word.length||p.ink.toLowerCase()===part.ink.toLowerCase())continue;
        const start=p.text.indexOf(word);
        if(start<0||p.text.indexOf(word,start+1)!==-1)continue;
        const [l,t,u,v]=p.rect,lines=p.text.split('\n'),lh=v/lines.length;
        const row=p.text.slice(0,start).split('\n').length-1,line=lines[row],top=t+lh*row;
        const ox=Math.min(l+u,x+w)-Math.max(x,l),oy=Math.min(top+lh,y+h)-Math.max(top,y);
        if(ox<.88*w||oy<.78*Math.min(h,lh)||Math.abs(y+h/2-top-lh/2)>.28*lh||h>1.4*lh||h<.6*lh)continue;
        if(p.text===word){
          if(w>u||w<u*.76||ox<.96*w||oy<.9*Math.min(lh,h)||word.length<4||h>lh*1.15||h<lh*.85)continue;
          if(w===u&&parts.indexOf(p)>parts.indexOf(part))continue;
        }else{
          measure.font=(p.bold?'bold ':'')+'32px "'+font+'","Noto Sans CJK JP",sans-serif';
          const whole=Math.max(1,width(line)),wordWidth=width(word),ratio=wordWidth/whole;
          const extent=Math.min(u,whole*lh/(32*1.18)),indent=p.align==='center'?.5:p.align==='right'?1:0;
          const rel=(width(line.slice(0,line.indexOf(word)))+wordWidth/2)/whole,mid=x+w/2-l;
          const err=Math.min(Math.abs(mid-rel*u),Math.abs(mid-(u-extent)*indent-rel*extent));
          if(w>Math.max(1.65*ratio*u,lh*2)||w<ratio*extent*.5||err>Math.max(.74*lh,u*(word.length>=4?.23:.09)))continue;
        }
        choices.push({p,start});
      }
      if(choices.length!==1)continue;
      const {p,start}=choices[0];
      if(!p.combined&&!p.originalSpans){p.originalSpans=p.spans;p.originalInk=p.ink;}
      if(!p.reused&&!p.emphasis)p.spans=formatRange(p.spans,start,start+word.length,part.ink,part.bold||undefined);
      if(p.text===word)p.ambiguous=true;
      p.combined=(p.combined||0)+1;part.mergedBy=p.id;
    }
    for(const item of texts)if(!item.mergedBy)detectRed(item);
    return parts;
  }
  function restoreOverlays(r){
    if(!r.combined)return;
    for(const q of items)if(q.mergedBy===r.id){delete q.mergedBy;q.noMerge=true;}
    r.combined=0;r.noMerge=true;r.spans=r.originalSpans||[];r.ink=r.originalInk||r.ink;r.ambiguous=false;r.fromPixels=false;
  }
    // Position ranges use textarea UTF-16 offsets. Font sizes are points internally.
  const toPoint=px=>Math.max(1,Math.min(400,Math.round(px*scale*7.5)/10));
  function rangeFormat(spans,a,b,value){
    const out=[];
    for(const [l,u,v] of spans||[]){
      if(u<=a||l>=b)out.push([l,u,v]);
      else{if(l<a)out.push([l,a,v]);if(u>b)out.push([b,u,v]);}
    }
    if(value&&a<b)out.push([a,b,value]);
    return out.sort((x,y)=>x[0]-y[0]);
  }
  function loadRich(r,data){
    const lines=r.text.split('\n');
    const usable=px=>px>0&&px<=r.rect[3]*1.25;
    if(data.p.length===lines.length)r.paras=data.p.map(([px,align,gap,bold,face])=>({
      size:usable(px)?toPoint(px):0,align,gap,bold,face
    }));
    for(const [word,px,n,face] of data.r){
      let a=-1;
      for(let j=0;j<n;j++){
        a=r.text.indexOf(word,j?a+word.length:0);if(a<0)break;
      }
      if(a<0){r.missed=true;continue;}
      if(usable(px))r.fs=rangeFormat(r.fs,a,a+word.length,toPoint(px));
      if(face)r.ff=rangeFormat(r.ff,a,a+word.length,face);
    }
  }
  function editRichText(r,text){
    if(r.text===text)return;
    // Once a user changes the wording, the source pixels no longer match.
    // Preserve confident line estimates instead of silently resetting them.
    const measured=autoRows(r);
    if(measured&&hasRich(r))r.paras=measured.map((v,i)=>{
      const para=r.paras?.[i]||{};
      return {...para,align:para.align||v.align,size:para.size||v.size};
    });
    for(const key of ['fs','ff'])if(r[key]?.length)r[key]=editedSpans(r.text,text,r[key]);
    if(!r.paras?.length)return;
    const old=r.text.split('\n'),next=text.split('\n');
    if(old.length===next.length)return;
    let a=0,b=0;
    while(a<Math.min(old.length,next.length)&&old[a]===next[a])a++;
    while(b<Math.min(old.length,next.length)-a&&old.at(-1-b)===next.at(-1-b))b++;
    const prev=r.paras;
    r.paras=next.map((s,i)=>({...prev[i<a?i:i>=next.length-b?i+old.length-next.length:Math.min(a,old.length-b-1)]}));
  }
  function autoRows(r){return !r.richOff&&r.size==null?typography.info(r)?.autoRows:null;}
  function hasRich(r){
    return outputFormat.value==='pptx'&&!r.vertical&&!!(r.paras?.some(v=>v&&(v.size||v.align||v.face||v.gap||v.ink||v.bold!=null))||r.fs?.length||r.ff?.length||autoRows(r));
  }
  function richLayout(r,ink,pt){
    if(!hasRich(r))return;
    const auto=autoRows(r),extra=inferred(r),spans=extra?.spans||r.spans,marks=extra?.markers||r.markers;
    let pos=0;
    const props=[spans||[],marks||[],r.fs||[],r.ff||[]],idx=[0,0,0,0];
    return r.text.split('\n').map((s,i)=>{
      const p=r.paras?.[i]||{},a=auto?.[i]||{};
      const size=p.size||a.size||pt,align=p.align||a.align||r.align,gap=p.gap||100;
      const runs=[],end=pos+s.length;
      do{
        let stop=end;
        const vals=props.map((list,k)=>{
          while(list[idx[k]]?.[1]<=pos)idx[k]++;
          const part=list[idx[k]];
          if(!part)return;
          if(part[0]>pos){stop=Math.min(stop,part[0]);return;}
          stop=Math.min(stop,part[1]);return part;
        });
        const [color,mark,sz,ff]=vals;
        runs.push({text:r.text.slice(pos,stop),size:sz?.[2]||size,face:ff?.[2]||p.face||font,
          ink:color?.[2]||p.ink||ink,mark:mark?.[2],bold:!!(color?.[3]||(p.bold??r.bold))});
        pos=stop;
      }while(pos<end);
      pos=end+1;
      return {align,gap,runs};
    });
  }
  function drawParagraphs(g,lines,box){
    g.save();g.textAlign='left';g.textBaseline='alphabetic';
    const face=v=>(v.bold?'bold ':'')+(v.size*4/3)+'px "'+v.face+'","Noto Sans CJK JP",sans-serif';
    const layout=lines.map(p=>{
      const widths=p.runs.map(v=>{g.font=face(v);return g.measureText(v.text).width;});
      const em=p.runs.reduce((n,v)=>Math.max(n,v.size),1)*4/3;
      return {p,widths,em,h:em*1.2*p.gap/100,w:widths.reduce((a,b)=>a+b,0)};
    });
    const total=layout.reduce((s,l)=>s+l.h,0);
    let y=box.y+(box.h-total)/2;
    for(const {p,widths,em,h,w} of layout){
      const baseline=y+h/2+em*.34;
      let x=box.x+(box.w-w)*(p.align==='center'?.5:p.align==='right'?1:0);
      p.runs.forEach((v,j)=>{
        const height=v.size*4/3;
        if(v.mark){g.fillStyle=v.mark;g.fillRect(x,baseline-height*.92,widths[j],height*1.12);}
        g.font=face(v);g.fillStyle=v.ink;g.fillText(v.text,x,baseline);x+=widths[j];
      });
      y+=h;
    }
    g.restore();
    return total>box.h*1.12||layout.some(t=>t.w>box.w*1.03);
  }
  function richControls(r,input,redraw){
    const id=k=>'rich'+k+r.id;
    const summary=E('summary',{text:'段落・選択文字の書式'});
    const msg=E('small',{role:'status',id:id('Info')});
    const row=(...nodes)=>E('div',{className:'fontLine'},nodes);
    const num=(k,title,max=400,min=1)=>E('input',{id:id(k),type:'number',title,'aria-label':title,min,max,step:.1,placeholder:'自動',value:''});
    const menu=(k,title,list)=>{
      const el=E('select',{id:id(k),title,'aria-label':title},list.map(([value,text])=>E('option',{value,text})));
      el.value=list[0][0];return el;
    };
    const faces=['Yu Gothic','Yu Mincho','Meiryo','BIZ UDPGothic','MS Gothic','MS Mincho','Arial','Aptos','Calibri','Times New Roman'];
    const family=menu('Face','選択文字のフォント',[['','フォントを選ぶ'],...faces.map(v=>[v,v])]);
    const size=num('Pt','選択文字のサイズ（pt）'),lineSize=num('LinePt','段落全体のサイズ（pt）'),gap=num('Gap','行間（%）',300,60);
    const align=menu('Align','段落の配置',[['','全体に従う'],['left','左揃え'],['center','中央揃え'],['right','右揃え']]);
    const weight=menu('Weight','段落の太さ',[['','太さは全体に従う'],['b','太字'],['n','標準']]);
    const which=menu('Index','対象の段落',[['0','1行目']]);
    function button(k,text,fn){
      const b=E('button',{id:id(k),type:'button',text});
      b.addEventListener('click',()=>{try{fn();}catch(e){msg.textContent=e.message;}});return b;
    }
    function viewLine(){
      const p=r.paras?.[+which.value]||{};
      lineSize.value=p.size||'';align.value=p.align||'';gap.value=p.gap||'';
      weight.value=p.bold==null?'':p.bold?'b':'n';
      const a=autoRows(r)?.[+which.value];lineSize.placeholder=a?.size?String(a.size):'自動';
      const where={center:'中央',left:'左揃え',right:'右揃え'};
      align.children[0].textContent=a?.align?'画像から推定・'+where[a.align]:'全体に従う';
    }
    which.addEventListener('change',viewLine);
    function sync(){
      const lines=input.value.split('\n'),i=Math.min(+which.value||0,lines.length-1);
      which.replaceChildren(...lines.map((s,j)=>E('option',{value:String(j),text:(j+1)+'行目　'+s.slice(0,14)})));
      which.value=String(i);viewLine();
    }
    function change(clear){
      const a=input.selectionStart||0,b=input.selectionEnd||0;
      need(b>a,'本文欄で、書式を変える文字を選択してください。');
      need(clear||size.value!==''||family.value,'サイズかフォントを指定してください。');
      if(!clear&&size.value!=='')need(+size.value>=1&&+size.value<=400,'1～400 ptで指定してください。');
      if(clear||size.value!=='')r.fs=rangeFormat(r.fs,a,b,clear?null:+size.value);
      if(clear||family.value)r.ff=rangeFormat(r.ff,a,b,clear?null:family.value);
      redraw();msg.textContent='「'+input.value.slice(a,b).slice(0,24)+'」の書式を'+(clear?'解除':'変更')+'しました。';
    }
    const set=button('Set','この段落に適用',()=>{
      need(lineSize.value===''||+lineSize.value>=1&&+lineSize.value<=400,'1～400 ptで指定してください。');
      need(gap.value===''||+gap.value>=60&&+gap.value<=300,'行間は60～300%で指定してください。');
      const i=+which.value;r.paras??=[];
      r.paras[i]={...r.paras[i],align:align.value,size:+lineSize.value||0,gap:+gap.value||0,bold:weight.value?weight.value==='b':null};
      redraw();msg.textContent=(i+1)+'行目に反映しました。';
    });
    const reset=button('Reset','全段落を共通書式に戻す',()=>{
      r.richOff=true;r.paras=[];r.ff=[];r.fs=[];sync();redraw();msg.textContent='部分色と蛍光ペンは維持しました。';
    });
    const panel=E('details',{id:id('Panel'),style:'flex-basis:100%;min-width:0;width:100%'},[summary,
      E('small',{text:'改行ごとに段落を選びます。文字の個別指定が優先されます。'}),
      row(which,align,weight),row(E('label',{text:'pt '},[lineSize]),E('label',{text:'行間 % '},[gap]),set),
      E('small',{text:'本文欄の文字を選択して変更'}),row(E('label',{text:'pt '},[size]),family),
      row(button('Apply','選択文字に適用',()=>change(false)),button('Clear','選択書式を解除',()=>change(true))),row(reset),msg]);
    panel.addEventListener('toggle',()=>{if(panel.open)sync();});
    input.addEventListener('click',()=>{
      if(panel.open&&input.selectionStart===input.selectionEnd){
        which.value=String(input.value.slice(0,input.selectionStart).split('\n').length-1);
        viewLine();
      }
    });
    r.richRefresh=()=>{
      panel.hidden=r.vertical||outputFormat.value!=='pptx';
      summary.textContent='段落・選択文字の書式'+(hasRich(r)?(autoRows(r)&&!r.paras?.length?'（画像から推定）':'（設定あり）'):'');
    };
    sync();return {panel,sync};
  }

  function textDetails(r,input,redraw){
    const partial=colorTools(r.id,input,()=>r.spans,v=>{r.spans=v;redraw();},()=>r.markers,v=>{r.markers=v;r.markEdited=true;redraw();});
    if(r.combined){
      const b=E('button',{type:'button',id:'unmerge'+r.id,text:'統合を戻す（'+r.combined+'件）'});
      b.title=items.filter(q=>q.mergedBy===r.id).map(q=>q.id+' '+q.text).join(' ／ ');
      b.addEventListener('click',()=>{restoreOverlays(r);showRows();redraw();});
      partial.fields.append(b);
    }
    if(r.fromPixels)partial.fields.append(E('small',{text:'画像から赤字を推定'}));
    if(r.kind==='text'){
      const rich=richControls(r,input,redraw),sync=partial.sync;
      partial.fields.append(rich.panel);partial.sync=()=>{sync();rich.sync();};
    }
    return partial;
  }

  const dashLabels={solid:'実線',dot:'点線',dash:'破線',lgDash:'長破線',dashDot:'一点鎖線',lgDashDotDot:'二点鎖線'};
  function tableNote(r){
    return r.kind==='shape'&&r.outline&&r.dash&&r.dash!=='solid'&&
      ['wedgeRectCallout','wedgeRoundRectCallout','wedgeEllipseCallout'].includes(r.preset)&&grid.onTable(r);
  }
  function isFrame(r){
    if(r.kind!=='shape'||!r.outline||r.layer==='back')return false;
    return r.layer==='frame'||r.transparent&&(r.frame||r.dash&&r.dash!=='solid')||tableNote(r);
  }
  function shapeData(r){
    return {name:r.id,frontBubble:frontBubbles.has(r),onGrid:grid.barShapes.has(r),shaft:grid.barShapes.has(r)?r.shaft:undefined,...coords(r),preset:r.preset,tip:r.preset==='wedgeRectCallout'?grid.tip(r):undefined,flipH:!!r.flipH,flipV:!!r.flipV,...(r.preset==='roundRect'&&r.radius!=null?{adj:Math.round(50000*radiusOf(r)/radiusLimit(r))}:{}),fill:r.transparent||isFrame(r)?null:r.fill,gradient:r.gradient,fillTo:r.fillTo,...inferred(r),line:r.outline?r.line:null,weight:r.weight,dash:r.dash||'solid',frame:!!isFrame(r),parent:isFrame(r)?undefined:enclosing(items.filter(a=>!grid.owns(a)&&(!grid.barShapes.has(r)||grid.barShapes.has(a))),r)?.id};
  }
  // Keep drawing units in 96-dpi slide pixels. Only fixed OOXML presets are allowed.
  // Relative paths approximate the default adjustments of DrawingML shapes.
  function polygon(k,w,h,shaft){
    const a=Math.min(w,h)/w,b=Math.min(w,h)/h;
    const flat={
      diamond:[[0,.5],[.5,0],[1,.5],[.5,1]],triangle:[[0,1],[.5,0],[1,1]],rtTriangle:[[0,0],[0,1],[1,1]],
      parallelogram:[[.25*a,0],[1,0],[1-.25*a,1],[0,1]],
      trapezoid:[[.25*a,0],[1-.25*a,0],[1,1],[0,1]],
      pentagon:[[.5,0],[1,.382],[.809,1],[.191,1],[0,.382]],
      hexagon:[[.25*a,0],[1-.25*a,0],[1,.5],[1-.25*a,1],[.25*a,1],[0,.5]],
      octagon:[[.293*a,0],[1-.293*a,0],[1,.293*b],[1,1-.293*b],[1-.293*a,1],[.293*a,1],[0,1-.293*b],[0,.293*b]],
      chevron:[[0,0],[1-.5*a,0],[1,.5],[1-.5*a,1],[0,1],[.5*a,.5]],
      homePlate:[[0,0],[1-.5*a,0],[1,.5],[1-.5*a,1],[0,1]],
      plus:[[.25*a,0],[1-.25*a,0],[1-.25*a,.25*b],[1,.25*b],[1,1-.25*b],[1-.25*a,1-.25*b],[1-.25*a,1],[.25*a,1],[.25*a,1-.25*b],[0,1-.25*b],[0,.25*b],[.25*a,.25*b]]
    };
    if(flat[k])return flat[k];
    if(k==='star5')return Array.from({length:10},(_,i)=>{
      const t=i*Math.PI/5,r=i%2?.382:1;
      return [.5+.52573*r*Math.sin(t),.55279*(1-r*Math.cos(t))];
    });
    const vertical=['upArrow','downArrow','upDownArrow'].includes(k),flip=k==='upArrow'||k==='leftArrow',t=(['leftRightArrow','upDownArrow'].includes(k) ? .30 : .50)*(vertical?b:a);
    const both=k==='leftRightArrow'||k==='upDownArrow';
    const inset=shaft?(1-shaft)/2:.25;
    const points=both?[[0,.5],[t,0],[t,.25],[1-t,.25],[1-t,0],[1,.5],[1-t,1],[1-t,.75],[t,.75],[t,1]]:
      [[0,inset],[1-t,inset],[1-t,0],[1,.5],[1-t,1],[1-t,1-inset],[0,1-inset]];
    return points.map(([u,v])=>{if(flip)u=1-u;return vertical?[v,u]:[u,v];});
  }
  // Used for previews and for individual pictures in compatibility mode.
  const isBracket=k=>/^(left|right)(Brace|Bracket)$/.test(k);
  function extraPath(g,k,w,h){
    const m=Math.min(w,h),a=m/w,b=m/h;
    const poly=pts=>{for(const [x,y] of pts)g.lineTo(x*w,y*h);g.closePath();};
    const paths={
      flowChartManualInput:[[0,.2],[1,0],[1,1],[0,1]],
      flowChartManualOperation:[[0,0],[1,0],[.8,1],[.2,1]],
      flowChartOffpageConnector:[[0,0],[1,0],[1,.8],[.5,1],[0,.8]],
      flowChartPreparation:[[.2,0],[.8,0],[1,.5],[.8,1],[.2,1],[0,.5]],
      flowChartInputOutput:[[.2,0],[1,0],[.8,1],[0,1]],
      foldedCorner:[[0,0],[1,0],[1,1-b/6],[1-a/6,1],[0,1]],
      snip1Rect:[[0,0],[1-a/6,0],[1,b/6],[1,1],[0,1]],
      snip2SameRect:[[0,b/6],[a/6,0],[1-a/6,0],[1,b/6],[1,1],[0,1]],
      snip2DiagRect:[[0,b/6],[a/6,0],[1,0],[1,1-b/6],[1-a/6,1],[0,1]],
      notchedRightArrow:[[0,.25],[1-a/2,.25],[1-a/2,0],[1,.5],[1-a/2,1],[1-a/2,.75],[0,.75],[a/4,.5]],
      stripedRightArrow:[[.16*a,.25],[1-a/2,.25],[1-a/2,0],[1,.5],[1-a/2,1],[1-a/2,.75],[.16*a,.75]],
      quadArrow:[[.5,0],[.68,.2],[.59,.2],[.59,.41],[.8,.41],[.8,.32],[1,.5],[.8,.68],[.8,.59],[.59,.59],[.59,.8],[.68,.8],[.5,1],[.32,.8],[.41,.8],[.41,.59],[.2,.59],[.2,.68],[0,.5],[.2,.32],[.2,.41],[.41,.41],[.41,.2],[.32,.2]],
      bentArrow:[[0,1],[0,.25],[.05,.1],[.23,0],[.72,0],[.72,-.25],[1,.125],[.72,.5],[.72,.25],[.3,.25],[.25,.3],[.25,1]].map(([x,y])=>[x,(y+.25)/1.25])
    };
    if(paths[k]){
      poly(paths[k]);
      if(k==='stripedRightArrow'){g.rect(0,h/4,m/24,h/2);g.rect(m/14,h/4,m/17,h/2);}
    }else if(k==='flowChartTerminator')g.roundRect(0,0,w,h,m/2);
    else if(k==='flowChartPredefinedProcess')g.rect(0,0,w,h);
    else if(k==='flowChartDelay'){g.moveTo(0,0);g.ellipse(w/2,h/2,w/2,h/2,0,-Math.PI/2,Math.PI/2);g.lineTo(0,h);g.closePath();}
    else if(k==='flowChartMultidocument'){
      for(let i=2;i>=0;i--){
        const x=i*w*.08,y=(2-i)*h*.1;
        g.moveTo(x,y);g.lineTo(x+.84*w,y);g.lineTo(x+.84*w,y+.66*h);
        g.bezierCurveTo(x+.56*w,y+.5*h,x+.3*w,y+.93*h,x,y+.72*h);g.closePath();
      }
    }else if(k==='round1Rect'||k==='round2SameRect'||k==='round2DiagRect'){
      const r=m/6;g.roundRect(0,0,w,h,k==='round1Rect'?[0,r,0,0]:k==='round2SameRect'?[r,r,0,0]:[r,0,r,0]);
    }else if(isBracket(k)){
      g.save();if(k.startsWith('right')){g.translate(w,0);g.scale(-1,1);}
      if(k.endsWith('Bracket')){g.moveTo(w,0);g.lineTo(0,0);g.lineTo(0,h);g.lineTo(w,h);}
      else{
        const v=Math.min(h/4,w/2);
        g.moveTo(w,0);g.quadraticCurveTo(w/2,0,w/2,v);g.lineTo(w/2,h/2-v);
        g.quadraticCurveTo(w/2,h/2,0,h/2);g.quadraticCurveTo(w/2,h/2,w/2,h/2+v);
        g.lineTo(w/2,h-v);g.quadraticCurveTo(w/2,h,w,h);
      }
      g.restore();
    }else if(k==='donut'){
      g.ellipse(w/2,h/2,w/2,h/2,0,0,2*Math.PI);g.moveTo(w-m/4,h/2);
      g.ellipse(w/2,h/2,w/2-m/4,h/2-m/4,0,0,-2*Math.PI,true);
    }else if(k==='star4'||k==='star8'){
      const n=k==='star4'?4:8;poly(Array.from({length:2*n},(_,i)=>{
        const r=i%2?(n===4?.125:.375):.5;return [.5+r*Math.sin(i*Math.PI/n),.5-r*Math.cos(i*Math.PI/n)];
      }));
    }else if(k==='cloud'){
      g.moveTo(.17*w,.86*h);
      for(const [x1,y1,x2,y2,x3,y3] of [[-.04,.84,-.04,.47,.09,.43],[.02,.24,.19,.04,.32,.13],[.39,-.03,.57,-.03,.65,.12],[.79,.03,.94,.18,.9,.36],[1.06,.42,1,.76,.87,.76],[.84,.96,.67,1,.55,.9],[.46,1.05,.24,1,.17,.86]])g.bezierCurveTo(x1*w,y1*h,x2*w,y2*h,x3*w,y3*h);
      g.closePath();
    }else if(k==='wedgeEllipseCallout'){
      g.ellipse(w/2,h/2,w/2,h/2,0,2.1,Math.PI*2+1.72);
      g.lineTo(w/3,1.125*h);g.closePath();
    }else if(k==='circularArrow'){
      g.ellipse(w/2,h/2,w*.45,h*.45,0,.6,2*Math.PI);
      g.lineTo(w,.5*h);g.lineTo(.855*w,.72*h);g.lineTo(.69*w,.5*h);
      g.ellipse(w/2,h/2,w*.26,h*.26,0,0,.6-2*Math.PI,true);g.closePath();
    }else return false;
    return true;
  }
  // One cubic outline per arrow. Shared by Canvas and DrawingML, in a 1000-square view box.
  function drawShape(g,q){
    if(q.preset==='cyclePair'){
      for(const lower of [false,true]){
        const half={...q,y:q.y+(lower?q.h/2:0),h:q.h/2,preset:'cycleHalf',
          flipH:!!q.flipH!==lower,flipV:!!q.flipV!==lower};
        if(q.flipV)half.y=q.y+(lower?0:q.h/2);
        if(lower&&q.fill&&!q.gradient)half.fill=q.fillTo||q.fill;
        drawShape(g,half);
      }
      return;
    }
    const {x,y,w,preset:k}=q,h=['wedgeRoundRectCallout','wedgeEllipseCallout'].includes(k)?q.h/1.125:q.h;
    g.save();g.translate(x+(q.flipH?w:0),y+(q.flipV?q.h:0));if(q.flipH||q.flipV)g.scale(q.flipH?-1:1,q.flipV?-1:1);g.beginPath();
    if(k==='cycleHalf'){
      for(const [i,row] of cyclePath.entries()){
        const values=row.map((v,j)=>v*(j%2?h/500:w/1000));
        if(!i)g.moveTo(...values);else if(values.length===2)g.lineTo(...values);else g.bezierCurveTo(...values);
      }
      g.closePath();
    }else if(k==='ellipse')g.ellipse(w/2,h/2,w/2,h/2,0,0,Math.PI*2);
    else if(k==='roundRect')g.roundRect(0,0,w,h,Math.min(w,h)*(q.adj==null?1/6:q.adj/100000));
    else if(k==='rect')g.rect(0,0,w,h);
    else if(k==='wedgeRectCallout'){
      const v=q.tip??.125;
      for(const [a,b] of [[v,0],[1,0],[1,1],[v,1],[v,2/3],[0,.5],[v,1/3]])g.lineTo(a*w,b*h);
      g.closePath();
    }
    else if(k==='can'){
      const r=Math.min(w,h)/8;
      g.ellipse(w/2,r,w/2,r,0,Math.PI,2*Math.PI);
      g.ellipse(w/2,h-r,w/2,r,0,0,Math.PI);g.closePath();
    }else if(k==='flowChartDocument'){
      g.moveTo(0,0);g.lineTo(w,0);g.lineTo(w,.8*h);
      g.bezierCurveTo(.67*w,.5*h,.33*w,1.2*h,0,.92*h);g.closePath();
    }else if(k==='wedgeRoundRectCallout'){
      const r=Math.min(w,h)/6;
      g.moveTo(r,0);g.arcTo(w,0,w,h,r);g.arcTo(w,h,0,h,r);
      g.lineTo(.42*w,h);g.lineTo(w/3,h*1.125);g.lineTo(.2*w,h);
      g.arcTo(0,h,0,0,r);g.arcTo(0,0,w,0,r);g.closePath();
    }else if(!extraPath(g,k,w,h)){
      for(const [u,v] of polygon(k,w,h,q.shaft))g.lineTo(u*w,v*h);
      g.closePath();
    }
    if(q.fill){
      g.fillStyle=q.fill;
      if(q.gradient&&q.fillTo){
        const ramp=g.createLinearGradient(0,0,q.gradient==='x'?w:0,q.gradient==='y'?h:0);
        ramp.addColorStop(0,q.fill);ramp.addColorStop(1,q.fillTo);g.fillStyle=ramp;
      }
      g.fill();
    }
    if(q.line){
      g.setLineDash((dashPatterns[q.dash]||[]).map(v=>v*q.weight));g.lineWidth=q.weight;g.strokeStyle=q.line;g.stroke();
      if(k==='flowChartPredefinedProcess'){g.beginPath();for(const x of [w/8,w*7/8]){g.moveTo(x,0);g.lineTo(x,h);}g.stroke();}
      if(k==='foldedCorner'){const f=Math.min(w,h)/6;g.beginPath();g.moveTo(w-f,h);g.lineTo(w-f*.8,h-f*.8);g.lineTo(w,h-f);g.stroke();}
      if(k==='can'){const r=Math.min(w,h)/8;g.beginPath();g.ellipse(w/2,r,w/2,r,0,0,Math.PI);g.stroke();}
    }
    g.restore();
  }

  // Keep figure placement and group ownership. Only the shape's own paint
  // goes into a transparent PNG. Text, table cells and neighbours stay out.
  const compatEnabled=()=>outputFormat.value==='pptx'&&compatToggle.checked;
  const rasterPreset=k=>k!=='rect'&&k!=='ellipse';
  function shapeCompatibility(redraw){
    const toggle=E('input',{id:'shapeCompat',type:'checkbox',checked:false,'aria-describedby':'shapeCompatInfo'});
    const info=E('small',{id:'shapeCompatInfo',role:'status'});
    const panel=E('div',{id:'shapeCompatPanel',hidden:true},[
      E('style',{text:'#shapeCompatPanel:not([hidden]){display:flex;align-items:center;gap:5px 14px;flex-wrap:wrap;margin:9px 0 3px;padding-top:9px;border-top:1px solid #b4d6cc}#shapeCompatPanel label{display:flex;align-items:center;gap:7px;font-size:14px;font-weight:650;cursor:pointer;color:#124e47}#shapeCompatPanel input{width:16px;height:16px;margin:0;min-height:0;padding:0;accent-color:#076b59}#shapeCompatInfo{font-size:12px;line-height:1.55;color:#345853}'}),
      E('label',{},[toggle,E('span',{text:'図形の互換モード'})]),info
    ]);
    toggle.addEventListener('change',()=>{if(source)redraw();});
    return {panel,toggle,info};
  }
  function compatSummary(figures){
    const count=figures.filter(r=>rasterPreset(r.preset)).length;
    const unknown=items.filter(r=>r.unknownTag&&['image','text'].includes(r.kind)&&!grid.owns(r)).length;
    compatPanel.hidden=outputFormat.value!=='pptx'||(!count&&!unknown&&!compatToggle.checked);
    compatInfo.textContent=(unknown?'未対応の図形 '+unknown+'件。':'')+
      (compatToggle.checked?'矢印・角丸など '+count+'件を個別のPNGにします。文字・表・四角形・楕円は編集できます。'+
        (unknown?'未対応部分は元画像の切り抜きか、文字を残した簡易枠にします。':''):
        'PowerPointで修復を求められたら、オンにして再保存してください。');
  }
  // For an unknown shape containing a label, a source crop would repeat
  // the label under the editable text. Substitute a plain, editable box.
  function simpleBox(r){
    if(!r.unknownTag||!compatEnabled()||grid.owns(r))return false;
    if(r.kind==='text')return !!r.text.trim();
    return r.kind==='image'&&items.some(t=>t.kind==='text'&&t.text.trim()&&contains(r,t));
  }
  function boxForUnknown(r){
    return {id:'Fallback '+r.id,fallbackOwner:r,kind:'shape',rect:r.rect,preset:'rect',transparent:r.unknownClear,
      fill:r.declaredFill||r.colors.fill,line:r.line,weight:r.weight,outline:r.outline,dash:'solid',layer:'auto'};
  }
  async function compatiblePages(pages){
    const result=[];
    for(const page of pages){
      if(!page.compat){result.push(page);continue;}
      const figures=[];
      for(const [i,q] of (page.figures||[]).entries()){
        if(!rasterPreset(q.preset)){figures.push(q);continue;}
        if(!Object.hasOwn(shapeTypes,q.preset)){
          figures.push({...q,preset:'rect',flipH:false,flipV:false});
          continue;
        }
        const pad=(q.line?q.weight*1.5:0)+.5,w=q.w+2*pad,h=q.h+2*pad;
        const factor=Math.min(3,3072/Math.max(w,h),Math.sqrt(3000000/(w*h)));
        const c=canvas(Math.max(1,Math.ceil(w*factor)),Math.max(1,Math.ceil(h*factor)));
        try{
          const g=ctx(c);
          g.scale(c.width/w,c.height/h);g.lineJoin='round';
          drawShape(g,{...q,x:pad,y:pad});
          const bytes=await png(c);
          figures.push({...q,compatImage:{file:'compat-'+(i+1)+'.png',bytes,x:q.x-pad,y:q.y-pad,w,h}});
        }finally{c.width=0;}
      }
      result.push({...page,figures});
    }
    return result;
  }

    const modes=[['pptx','PowerPoint（PPTX）'],['flow','Word（本文優先）'],['fixed','Word（配置優先）'],['xlsx','Excel（数値を判定）'],['xlsxText','Excel（すべて文字列）'],['csv','CSV（表ごと）']];
  const enginePick=E('select',{id:'pptEngine',hidden:true},[E('option',{value:'native',text:'ネイティブ'})]);
  enginePick.value='native';
  const outputFormat=E('select',{id:'outputFormat','aria-label':'保存形式'},modes.map(([value,text])=>E('option',{value,text})));
  outputFormat.value='pptx';
  const outputHint=E('small',{id:'outputHint',role:'status'});
  if(outputHint.style)outputHint.style.cssText='display:block;max-width:30em;white-space:normal;font-size:12px;line-height:1.5;color:#29545c';
  const engineBar=E('span',{},[enginePick,E('label',{text:'保存形式 '},[outputFormat]),outputHint]);
  function formatName(){
    const f=outputFormat.value;
    if(sheetMode()){
      outputHint.textContent=f==='csv'?'表だけを保存。複数表はZIP。先頭の0を保つにはExcel形式を推奨。':(f==='xlsxText'?'すべて文字列。':'数値・割合を自動判定。')+'表ごとに別シート。読取後は「表・グリッド」で修正できます。';
      return f==='csv'?'CSV':'Excel（XLSX）';
    }
    outputHint.textContent=f==='flow'?'A4縦に段落・表・図版を並べます。表はセルを維持。飾り図形と背景は省略。プレビューは読取位置です。':f==='fixed'?'A4に文字枠・図形・表を配置。向きは自動。保存後にWordで位置と改行を確認してください。':'';
    return f==='pptx'?'PPTX':'Word（DOCX）';
  }
  formatName();
  async function writeDeck(pages,baseName){
    const f=outputFormat.value;
    if(sheetMode())return exportSheets(pages,baseName,f);
    if(f==='flow'||f==='fixed'){
      return {name:baseName+'-'+f+'.docx',blob:nativeWord(f==='fixed'?gridPages(pages,'native'):pages,f==='fixed'),label:f==='flow'?'Word（本文優先）':'Word（配置優先）'};
    }
    const deck=gridPages(pages,'native');
    const compatible=deck.some(p=>p.compat);
    const prepared=compatible?await compatiblePages(deck):deck;
    return {name:baseName+(compatible?'-compat':'-native')+'.pptx',blob:await nativeDeck(prepared),
      label:compatible?'PowerPoint（図形の互換モード）':'PowerPoint'};
  }

    // The detector scans thin contrasting strokes in two directions, then
  // clusters intersecting segments. It does not read any text from pixels.
  function gridScan(area,contrast=24){
    const [ox,oy,aw,ah]=area;
    const k=Math.min(1,2200/Math.max(aw,ah)),w=Math.round(aw*k),h=Math.round(ah*k);
    if(w<20||h<20)return [];
    const temp=canvas(w,h),g=ctx(temp);g.drawImage(source,ox,oy,aw,ah,0,0,w,h);
    const px=g.getImageData(0,0,w,h).data;
    const {max,abs}=Math;
    const delta=(a,b)=>max(abs(px[a]-px[b]),abs(px[a+1]-px[b+1]),abs(px[a+2]-px[b+2]));
    function strokes(vertical){
      const n=vertical?w:h,m=vertical?h:w,di=vertical?4:4*w,dj=vertical?4*w:4;
      const list=[],min=Math.max(12,Math.min(38,Math.round(m*.04)));
      for(let i=0;i<n;i++){
        let start=-1,last=-1;
        const flush=()=>{
          if(start>=0&&last-start>=min){
            let found;
            for(let l=list.length-1;l>=0&&list[l].end>=i-6;l--){
              const a=list[l];
              if(a.end>=i-1&&i-a.top<=9&&a.b>=start-3&&a.a<=last+3){found=a;break;}
            }
            if(found){found.end=i;found.p=(i+found.top)/2;found.a=Math.min(found.a,start);found.b=Math.max(found.b,last);}
            else list.push({top:i,end:i,p:i,a:start,b:last});
          }
          start=-1;
        };
        for(let j=0;j<m;j++){
          const at=i*di+j*dj;
          let on=false;
          for(const offset of [2,5]){
            if(i+offset>=n&&i-offset<0)continue;
            if((i<offset||delta(at,at-offset*di)>contrast)&&(i+offset>=n||delta(at,at+offset*di)>contrast)){on=true;break;}
          }
          if(on){if(start<0)start=j;last=j;}else if(start>=0&&j-last>3)flush();
        }
        flush();
      }
      return list.sort((a,b)=>(b.b-b.a)-(a.b-a.a)).slice(0,650);
    }
    const vs=strokes(true),hs=strokes(false),all=[...vs,...hs],parent=all.map((a,i)=>i);
    function find(i){while(parent[i]!==i){parent[i]=parent[parent[i]];i=parent[i];}return i;}
    const crosses=(v,y)=>v.a<=y.p+6&&v.b>=y.p-6&&y.a<=v.p+6&&y.b>=v.p-6;
    vs.forEach((v,i)=>hs.forEach((y,j)=>{if(crosses(v,y))parent[find(i)]=find(vs.length+j);}));
    const groups=new Map();
    all.forEach((s,i)=>{const id=find(i);if(!groups.has(id))groups.set(id,[[],[]]);groups.get(id)[i<vs.length?0:1].push(s);});
    const result=[];
    for(let [v,y] of groups.values()){
      if(v.length<2||y.length<2)continue;
      for(let pass=0;pass<2;pass++){
        v=v.filter(a=>y.filter(b=>crosses(a,b)).length>=2);
        y=y.filter(a=>v.filter(b=>crosses(b,a)).length>=2);
      }
      const edges=list=>{
        const values=[];
        for(const p of list.map(s=>s.p).sort((a,b)=>a-b))if(!values.length||p-values.at(-1)>5)values.push(p);
        return values;
      };
      const X=edges(v),Y=edges(y);
      if(X.length<2||Y.length<2||X.length+Y.length<5||X.length>41||Y.length>121)continue;
      const cols=X.length-1,rows=Y.length-1;
      if(X[cols]-X[0]<32||Y[rows]-Y[0]<20)continue;
      const present=(list,p,a,b)=>list.some(s=>Math.abs(s.p-p)<=5&&s.a<=a+(b-a)*.27&&s.b>=a+(b-a)*.73);
      const merge=[],seen=new Set();
      for(let i=0;i<rows;i++)for(let j=0;j<cols;j++){
        if(seen.has(i*cols+j))continue;
        const todo=[[i,j]],cells=[];
        while(todo.length){
          const [r,c]=todo.pop(),id=r*cols+c;if(seen.has(id))continue;
          seen.add(id);cells.push([r,c]);
          for(const d of [-1,1]){
            if(c+d>=0&&c+d<cols&&!present(v,X[Math.max(c,c+d)],Y[r],Y[r+1]))todo.push([r,c+d]);
            if(r+d>=0&&r+d<rows&&!present(y,Y[Math.max(r,r+d)],X[c],X[c+1]))todo.push([r+d,c]);
          }
        }
        if(cells.length>1){
          const rr=Math.max(...cells.map(a=>a[0]))-i+1,cc=Math.max(...cells.map(a=>a[1]))-j+1;
          if(rr*cc===cells.length&&cells.every(a=>a[1]>=j))merge.push([i,j,rr,cc]);
        }
      }
      const line=dominant([v[0],y[0]].flatMap((s,q)=>Array.from({length:21},(_,i)=>{
        const m=Math.round(s.a+(s.b-s.a)*i/20),p=Math.round(s.p),o=4*(q?p*w+m:m*w+p);
        return px.subarray(o,o+3);
      })));
      const weight=Math.min(5,Math.max(.5,Math.round((v[0].end-v[0].top+1)*scale/k*2)/2));
      result.push({x:X.map(p=>Math.round(ox+p*aw/w)),y:Y.map(p=>Math.round(oy+p*ah/h)),merge,line:hex(line),weight});
    }
    return result.sort((a,b)=>(b.x.length-1)*(b.y.length-1)-(a.x.length-1)*(a.y.length-1)).slice(0,24);
  }

  function tableEditor(surface,redraw){
    let tables=[],at=0,row=0,col=0,gesture=null,tool='',past=[],future=[],serial=0;
    const current=()=>tables[at],copy=a=>JSON.parse(JSON.stringify(a));
    const note=E('div',{id:'gridNote',role:'status'});
    const area=t=>[t.x[0],t.y[0],t.x.at(-1)-t.x[0],t.y.at(-1)-t.y[0]];
    const within=(r,t)=>{
      const [l,u,w,h]=area(t),[x,y,a,b]=r.rect;
      return x+a/2>=l&&y+b/2>=u&&x+a/2<l+w&&y+b/2<u+h&&a<=w*1.12&&b<=h*1.12;
    };
    // Use a local overlap test independent of ownership (owns also calls isFrame).
    function onTable(r){
      const [x,y,w,h]=r.rect;
      return tables.some(t=>{
        if(isPoster(t))return false;
        const [a,b,u,v]=area(t);
        return t.mode!=='image' && Math.max(0,Math.min(x+w,a+u)-Math.max(x,a))*
          Math.max(0,Math.min(y+h,b+v)-Math.max(y,b))>=w*h*.65;
      });
    }
    // Snap only the junction of the tail to a nearby column boundary.
    // Keep the outer edge of the arrow and the opposite edge fixed.
    function tip(r){
      const [x,y,w,h]=r.rect;
      if(!isFrame(r)||!onTable(r)){
        if(!state.bound||state.analysisReuse||r.transparent||!r.recognized)return .125;
        // Keep the face inside the recognised bounds and shorten only the tail.
        let limit=.125;
        for(const p of items){
          const [a,b,u,v]=p.rect;
          if(p.kind!=='text'||p.mergedBy||!p.text.trim()||a<x||a+u>x+w||b<y||b+v>y+h)continue;
          const inset=r.flipH?x+w-a-u:a-x;
          limit=Math.min(limit,Math.max(.006,(inset-Math.max(2,Math.min(h*.16,w*.04)))/w));
        }
        return limit;
      }
      const dir=r.flipH?-1:1,start=r.flipH?x+w:x;
      let best=.125,delta=Infinity;
      for(const t of tables){
        if(isPoster(t)||t.mode==='image'||y+h/2<t.y[0]||y+h/2>t.y.at(-1))continue;
        for(const edge of t.x){
          const v=((edge-start)*dir+1)/w;
          if(v>=.026&&v<=.175&&Math.abs(v-.085)<delta){delta=Math.abs(v-.085);best=v;}
        }
      }
      return best;
    }
    const owns=r=>r.sourceHint?!restoreOn.checked||!posterMode():r.posterBase?!tables.some(t=>t.name===r.posterBase&&isPoster(t)):
      !isFrame(r)&&(!!r.mergedBy||screenOnly(r)||tables.some(t=>{
      if(isPoster(t))return !!t.residual?.some(q=>q.ids.includes(r.id)&&r.text===r.readText&&!r.replaced);
      if(t.mode==='image'&&within(r,t))return true;
      return t.consumed.includes(r.id)&&!t.cards?.some(a=>a.ids.includes(r.id)&&activeCard(t,a));
    }));
    const save=()=>({tables:copy(tables),at,row,col,items:items.slice()});
    const restore=s=>{tables=s.tables;at=s.at;row=s.row;col=s.col;items=s.items;};
    const remember=s=>{past.push(s);if(past.length>16)past.shift();future=[];};
    function update(msg=''){
      tool='';gesture=null;if(surface.style)surface.style.cursor='';
      sourceToggle.value='0';sync();showRows();redraw();note.textContent=msg;
    }
    function change(fn,msg){
      if(!source||busy)return;
      const before=save();
      try{const info=fn();
        for(let i=0;i<tables.length;i++){
          const t=tables[i];
          if(t.poster&&before.tables[i]?.name===t.name&&JSON.stringify(before.tables[i])!==JSON.stringify(t))delete t.poster;
        }
        remember(before);update(info||msg);}
      catch(e){restore(before);sync();redraw();note.textContent=e.message;}
    }
    function run(fn){return e=>{if(busy)return;try{fn(e);}catch(err){note.textContent=err.message;}};}
    const button=(id,text,fn)=>{
      const b=E('button',{id:'grid'+id,type:'button',text});b.addEventListener('click',run(fn));return b;
    };
    const edit=(id,text,fn)=>button(id,text,()=>change(()=>fn(current()),text+'を反映しました。'));
    const field=(id,type,value,extra={})=>E('input',{id:'grid'+id,type,value:String(value),...extra});
    const count=(id,max)=>field(id,'number',1,{min:1,max,step:1});
    const select=(id,values)=>{
      const n=E('select',{id:'grid'+id},values.map(([value,text])=>E('option',{value,text})));
      n.value=values[0]?.[0]||'';return n;
    };
    const label=(text,node)=>E('label',{},[E('span',{text}),node]);
    const line=(...children)=>E('div',{className:'gt-row'},children);
    const rows=count('Rows',120),cols=count('Cols',40);
    rows.value='3';cols.value='4';
    const pick=select('Select',[]),mode=select('Mode',[['auto','自動（独自版は標準表）'],['native','標準表（独自版）'],['shapes','図形グリッド'],['image','元画像を切り抜く']]);
    const rnum=count('Row',120),cnum=count('Col',40),rs=count('SpanRows',120),cs=count('SpanCols',40);
    const hierarchy=select('Hierarchy',[['auto','元画像から自動調整'],['off','従来の書式']]);
    const hierarchyRow=line(label('PowerPointの分類番号・見出し注記',hierarchy));
    const wrapping=select('Wrap',[['auto','改行を保持・長文は折り返す'],['fixed','入力した改行だけを使う']]);
    const text=E('textarea',{id:'gridText',rows:3,'aria-label':'セルの文字',placeholder:'セルの文字を入力'});
    const fill=field('Fill','color','#ffffff'),ink=field('Ink','color','#152e42'),border=field('Line','color','#445566');
    const weight=field('Weight','number',1,{min:0,max:10,step:.5}),size=field('Size','number',14,{min:1,max:200});
    const bold=field('Bold','checkbox',1),align=select('Align',[['left','左'],['center','中央'],['right','右']]),vertical=select('Vertical',[['top','上'],['middle','中央'],['bottom','下']]);
    const scope=select('Scope',[['cell','選択セル'],['row','行全体'],['column','列全体'],['all','表全体']]);
    const undo=button('Undo','元に戻す',()=>{if(past.length){future.push(save());restore(past.pop());update('元に戻しました。');}});
    const redo=button('Redo','やり直す',()=>{if(future.length){past.push(save());restore(future.pop());update('やり直しました。');}});
    const info=E('small',{}),lineStatus=E('small',{});
    function sequence(a,b,n){
      need(Number.isInteger(n)&&n>=1&&n<=120&&b-a>=n,'行数・列数と表の幅・高さを確認してください。');
      return Array.from({length:n+1},(_,i)=>Math.round(a+(b-a)*i/n));
    }
    function pickCell(t,r,c){
      const a=gridOwners(t)[r]?.[c];if(a){row=a.r;col=a.c;}
    }
    function blank(){return {text:'',fill:'#ffffff',ink:'#1c3444',align:'left',valign:'middle',bold:false,size:14};}
    // A schedule symbol is a separate layer. Keep the original cells for
    // spreadsheet export, undo and editing; change only the PPTX drawing.
    const barShapes=new Set(),barLabels=[],barCells=new Set();
    const isBar=p=>p.kind==='shape'&&p.layer==='auto'&&!p.transparent&&
      ['homePlate','rightArrow','leftArrow','chevron','leftRightArrow'].includes(p.preset);
    // A graphic comparison grid can have both a complete cell transcription
    // and separately positioned labels. Match within ONE merged cell only.
    const compactValue=s=>s.replace(/\s/g,'');
    function comparisonCells(t,parts){
      if(outputFormat.value!=='pptx'||!state.bound||state.analysisReuse||t.x.length>17||t.y.length>25)return;
      const all=parts.filter(q=>q.recognized&&!q.mergedBy&&!q.vertical&&!isFrame(q)&&within(q,t));
      const panels=all.filter(q=>q.kind==='shape'&&!q.transparent&&['rect','roundRect'].includes(q.preset));
      if(panels.length<2)return;
      const arrows=all.filter(isBar),candidates=[];
      gridVisit(t,(cell,b,r,c,text,raw)=>{
        if(!text.trim()||text!==raw.text||b.w<45||b.h<28)return;
        const inside=q=>{
          const [x,y,w,h]=q.rect;
          return x+w/2>=b.x&&x+w/2<b.x+b.w&&y+h/2>=b.y&&y+h/2<b.y+b.h;
        };
        const closeToCell=q=>q.rect.every((v,i)=>Math.abs(v-[b.x,b.y,b.w,b.h][i])<=Math.max(3,(i%2?b.h:b.w)*.035));
        const bg=panels.find(q=>inside(q)&&closeToCell(q));
        const labels=all.filter(q=>q.kind==='text'&&inside(q)&&q.text.trim()&&!q.uncertain);
        const insets=panels.filter(p=>inside(p)&&!closeToCell(p)&&p.rect[2]*p.rect[3]<b.w*b.h*.82&&labels.some(q=>contains(p,q)));
        const pointers=arrows.filter(p=>inside(p)&&labels.some(q=>contains(p,q)));
        const normal=labels.filter(q=>!pointers.some(p=>contains(p,q)));
        const ordered=arr=>arr.slice().sort((a,b)=>a.rect[1]-b.rect[1]||a.rect[0]-b.rect[0]);
        // Exact sequence after line break/width normalization. An arrow may
        // be transcribed separately, or as the last part of the cell.
        const matches=arr=>compactValue(arr.map(q=>q.text).join(''))===compactValue(text);
        if(!matches(ordered(labels))&&!matches(ordered(normal))&&
          !matches([...ordered(normal),...ordered(labels.filter(q=>!normal.includes(q)))]))return;
        candidates.push({raw,b,r,c,text,bg,labels,insets,pointers});
      });
      if(candidates.filter(g=>g.insets.length).length<2)return;
      // A compact corner heading sometimes has no standalone text box.
      // Cap its size at the measured ink height and the native cell width.
      const corner=t.cells[0][0];
      if(corner.isHeader&&corner.lineHints?.sizes?.length>=2&&corner.text.length<42){
        corner.size=Math.max(corner.size,Math.min(48,...corner.lineHints.sizes));
      }
      t.cards=[];
      for(const {raw,b,r,c,text,bg,labels,insets,pointers} of candidates){
        if(bg)raw.fill=bg.declaredFill||bg.fill;
        if(!insets.length&&!pointers.length&&labels.length===1){
          // Single captions remain editable directly inside the table.
          const q=labels[0];
          raw.ink=q.ink;raw.bold=q.bold;raw.align=q.align;
          raw.size=Math.max(7,Math.min(80,fit(q)));delete raw.lineHints;
          if(!t.consumed.includes(q.id))t.consumed.push(q.id);
          continue;
        }
        for(const arrow of pointers){
          if(!['leftArrow','rightArrow'].includes(arrow.preset))continue;
          const runs=labels.filter(q=>contains(arrow,q));
          if(runs.length<2)continue;
          const [,y,,h]=arrow.rect;
          const extent=Math.max(...runs.map(q=>Math.abs(q.rect[1]+q.rect[3]/2-y-h/2)+q.rect[3]/2));
          arrow.shaft=Math.max(.5,Math.min(.78,2*extent/h+.04));
        }
        const shapes=[...insets,...pointers];
        const ids=[...labels,...shapes].map(q=>q.id);
        t.cards.push({r,c,text,ids,bounds:[b.x,b.y,b.w,b.h]});
      }
      if(t.cards.length)t.weight=Math.max(t.weight,Math.min(2.5,scale*3));
    }
    function activeCard(t,card){
      return outputFormat.value==='pptx'&&t.mode!=='image'&&t.cells[card.r]?.[card.c]?.text===card.text&&
        t.x[card.c]===card.bounds[0]&&t.y[card.r]===card.bounds[1];
    }
    function prepareBars(figures){
      barShapes.clear();barLabels.length=0;barCells.clear();
      if(outputFormat.value!=='pptx'||!state.bound||state.analysisReuse)return;
      for(const t of tables)for(const card of t.cards||[]){
        if(isPoster(t)||!activeCard(t,card))continue;
        barCells.add(t.cells[card.r][card.c]);
        for(const p of figures)if(p.layer==='auto'&&card.ids.includes(p.id))barShapes.add(p);
      }
      const arrows=figures.filter(p=>isBar(p)&&!barShapes.has(p));
      if(!arrows.length)return;
      for(const t of tables){
        if(isPoster(t)||t.mode==='image')continue;
        const owners=gridOwners(t);
        for(const p of arrows){
          const [x,y,w,h]=p.rect;
          if(!within(p,t)||w<h*.9||h<8||x<t.x[0]-2||x+w>t.x.at(-1)+2)continue;
          const r=t.y.findIndex(k=>k>y+h/2)-1,top=t.y[r],bot=t.y[r+1];
          if(r<0||y<top-2||y+h>bot+2||h<(bot-top)*.22)continue;
          const badges=figures.filter(q=>q.preset==='ellipse'&&q.layer==='auto'&&contains(p,q));
          const updates=[],labels=[];
          let safe=true;
          for(let c=0;c<t.cells[r].length;c++){
            const l=t.x[c],right=t.x[c+1],cell=t.cells[r][c];
            if(Math.min(x+w,right)-Math.max(x,l)<=2)continue;
            const owner=owners[r][c];
            if(owner.w!==1||owner.h!==1||cell.isHeader||barCells.has(cell)){safe=false;break;}
            if(cell.text.trim()){
              const matches=badges.filter(b=>b.rect[0]+b.rect[2]/2>=l&&b.rect[0]+b.rect[2]/2<right);
              // Do not cover a paragraph, a vertical label, or an ambiguous cell.
              if(matches.length!==1||!/^\S{1,3}$/u.test(cell.text)||cell.spans?.length||cell.markers?.length){safe=false;break;}
              const b=matches[0],box=coords(b);
              const size=Math.min(cell.size||14,box.h*.53,box.w*.55/Array.from(cell.text).length);
              labels.push({...box,barLabel:true,name:b.id+' label',parent:b.id,text:cell.text,size,align:'center',valign:'mid',
                color:cell.ink,bold:cell.bold,typeface:font,autoFit:'shrink'});
            }
            updates.push(cell);
          }
          if(!safe||!updates.length)continue;
          barShapes.add(p);for(const b of badges)barShapes.add(b);
          barLabels.push(...labels);
          for(const cell of updates)barCells.add(cell);
        }
      }
    }
    function paintBarLabels(g){
      if(sourceToggle.value!=='0')return;
      g.save();g.textAlign='center';g.textBaseline='middle';
      for(const q of barLabels){
        g.font=(q.bold?'bold ':'')+q.size*4/3+'px "'+font+'","Noto Sans CJK JP",sans-serif';
        g.fillStyle=q.color;g.fillText(q.text,q.x+q.w/2,q.y+q.h/2);
      }
      g.restore();
    }
    // Sample narrow strips above/below the bar so its paint is not
    // mistaken for the fill of an entire year column.
    function barBackground(t,parts,lines){
      if(!state.bound||state.analysisReuse||sheetMode())return;
      for(const p of parts){
        if(!isBar(p)||!within(p,t))continue;
        const [x,y,w,h]=p.rect,r=t.y.findIndex(v=>v>y+h/2)-1;
        if(r<0||lines[r].gridRow.style.fill||t.cells[r][0].isHeader)continue;
        const top=t.y[r],bot=t.y[r+1];
        if(y<top-2||y+h>bot+2||h<(bot-top)*.22)continue;
        const strips=[[top,y],[y+h,bot]].filter(([a,b])=>b-a>=8);
        if(!strips.length)continue;
        t.cells[r].forEach((cell,c)=>{
          const l=t.x[c],u=t.x[c+1];
          if(Math.min(x+w,u)-Math.max(x,l)<(u-l)*.42)return;
          const points=[];
          for(const [a,b] of strips){
            const s=ctx(source).getImageData(Math.floor(l),Math.floor((a+b)/2),Math.max(1,Math.floor(u-l)),1).data;
            for(let i=0;i<24;i++){
              const k=4*Math.floor((.12+.76*i/24)*s.length/4);
              if(s[k+3]===255)points.push(s.subarray(k,k+3));
            }
          }
          const rgb=dominant(points);
          if(points.filter(q=>distance(q,rgb)<18).length>=strips.length*19){
            cell.fill=hex(rgb);
            if(!lines[r].gridRow.style.color)cell.ink=rgb[0]*.213+rgb[1]*.715+rgb[2]*.072<125?'#ffffff':'#152f3d';
          }
        });
      }
    }
    function sampled(t,r,c){
      const a=Math.floor(t.x[c]),b=Math.floor(t.y[r]),w=Math.max(1,Math.ceil(t.x[c+1])-a),h=Math.max(1,Math.ceil(t.y[r+1])-b);
      const g=ctx(source),x=a+Math.floor(w*.12),y=b+Math.floor(h*.14),ww=Math.max(1,Math.floor(w*.76)),hh=Math.max(1,Math.floor(h*.72));
      const data=g.getImageData(x,y,ww,hh).data,colors=[];
      const step=Math.ceil(Math.sqrt(ww*hh/640));
      for(let j=0;j<hh;j+=step)for(let i=0;i<ww;i+=step){
        const p=4*(j*ww+i);colors.push(data.subarray(p,p+3));
      }
      const rgb=dominant(colors);
      return {...blank(),fill:hex(rgb),ink:rgb[0]*.213+rgb[1]*.715+rgb[2]*.072<125?'#ffffff':'#152f3d'};
    }
    // Only classify isolated, centered labels. Never substitute a glyph or infer
    // a level from a substring elsewhere on the slide.
    function classifyCell(cell,lines,bands,widths,w){
      const first=lines[0],roman=/^(?:[Ⅰ-Ⅻ]|I{1,3}|IV|VI{0,3}|IX|XI{0,2})$/.test(first);
      const label=cell.isHeader?null:roman?'roman':/^[①-⑳⓪❶-❿]$/.test(first)?'circle':null;
      const note=cell.isHeader&&lines.length>1&&/^[（(]/.test(lines[1])&&/[）)]$/.test(lines.at(-1));
      if((!label&&!note)||lines.length>bands.length||(label&&widths[0]>w*.32))return;
      const body=bands.slice(1).sort((a,b)=>a-b),mid=body[Math.floor(body.length/2)];
      if(body.at(-1)>body[0]*1.45||bands[0]<(note?1.14:1.03)*mid||bands[0]>mid*2.6)return;
      // When recognition preserved the number but lost body breaks, use the
      // measured widths to split only the second paragraph at grapheme edges.
      const starts=[first.length+1],recovered=lines.length<bands.length;
      if(recovered){
        if(lines.length!==2||!gridSegments)return;
        const segments=Array.from(gridSegments.segment(lines[1]));
        if(segments.length<2*body.length)return;
        measure.font='100px "'+font+'","Noto Sans CJK JP",sans-serif';
        const lengths=[0];
        for(const {segment} of segments)lengths.push(lengths.at(-1)+measure.measureText(segment).width/100);
        const total=widths.slice(1).reduce((a,b)=>a+b,0),unit=total/lengths.at(-1);
        if(!(unit>=mid*.75&&unit<=mid*1.5))return;
        // Prefer a nearby word boundary over splitting a word. Particle and
        // punctuation endings are useful when a narrow glyph skews ink width.
        const words=new Set(Array.from(new Intl.Segmenter('ja',{granularity:'word'}).segment(lines[1]),s=>s.index));
        let used=0,prev=0;
        for(let i=1;i<bands.length-1;i++){
          used+=widths[i];
          const target=used/unit;
          let best=-1,cost=Infinity;
          for(let j=prev+1;j<segments.length;j++){
            const delta=lengths[j]-target;
            if(delta>1.05)break;
            if(delta< -1.05)continue;
            const l=segments[j-1].segment,r=segments[j].segment;
            if(/^[、。，．・：；？！）」』】〉》ーぁぃぅぇぉゃゅょっァィゥェォャュョッ]/.test(r)||
               /[（「『【〈《]$/.test(l)||/[a-zA-Z0-9]$/.test(l)&&/^[a-zA-Z0-9]/.test(r))continue;
            const word=words.has(segments[j].index);
            const preferred=word&&/[のはにとをでがも、。・]$/.test(l);
            if(!preferred&&Math.abs(delta)>.55)continue;
            const score=Math.abs(delta)+(word?0:1)-(preferred ? .25 : 0);
            if(score<cost){best=j;cost=score;}
          }
          if(best<0)return;
          starts.push(first.length+1+segments[best].index);prev=best;
        }
      }
      const sizes=bands.map((n,i)=>(i?mid*.83:n*(label ? .99 : .83))*scale);
      return {label,sizes,cuts:recovered?starts:null,recovered};
    }
    function sampleLineHints(t){
      gridVisit(t,(cell,b,r,c,text,raw)=>{
        const lines=text.split('\n');
        if(!text||lines.length>32||lines.some(s=>!s.trim()))return;
        const inset=3,x=Math.ceil(b.x)+inset,y=Math.ceil(b.y)+inset,w=Math.floor(b.w)-2*inset,h=Math.floor(b.h)-2*inset;
        if(w<8||h<7||w*h>500000)return;
        const g=ctx(source),px=g.getImageData(x,y,w,h).data,fg=parseInt(cell.ink.slice(1),16),bg=parseInt(cell.fill.slice(1),16);
        const luma=v=>.213*(v>>16)+.715*(v>>8&255)+.072*(v&255),f=luma(fg),base=luma(bg);
        if(Math.abs(f-base)<60)return;
        const sign=f>base?1:-1,limit=Math.max(45,Math.abs(f-base)*.49),bands=[],widths=[],centers=[];let start=-1,left=w,right=-1;
        // A sans-serif Ⅰ can be a single narrow stroke in a wide cell.
        const minInk=Math.max(2,Math.min(6,Math.floor(w*.018)));
        const thin=!cell.isHeader&&lines.length>1&&/^[ⅠI]$/.test(lines[0]);
        for(let j=0;j<=h;j++){
          let hits=0,l=w,r=-1;
          if(j<h)for(let i=0;i<w;i++){const k=4*(j*w+i);if(sign*(.213*px[k]+.715*px[k+1]+.072*px[k+2]-base)>limit){hits++;l=Math.min(i,l);r=i;}}
          if((hits>=minInk||thin&&!bands.length&&hits>=2&&Math.abs(l+r+1-w)<=w*.07)&&hits<w*.94){if(start<0)start=j;left=Math.min(left,l);right=Math.max(right,r);}
          else if(start>=0){if(j-start>=3){centers.push((left+right+1-w)/2);bands.push(j-start);widths.push(right-left+1);}start=-1;left=w;right=-1;}
        }
        if(state.bound&&!state.analysisReuse&&bands.length>=2&&bands.length<=12&&text.length<=500&&
           bands.every(n=>n>=5&&n*scale<=100)&&centers.every(d=>Math.abs(d)<=Math.max(1.5,w*.035))){
          const levels=classifyCell(cell,lines,bands,widths,w);
          if(levels)raw.levels={...levels,text};
        }
        if(lines.length===1&&text.length<=900){
          // Recognise list entries only inside a single cell. Boundaries never remove characters.
          let breaks=[];
          if(/^[○〇●・]/u.test(text)){
            const entries=[...text.matchAll(/[○〇●]/gu)].map(v=>v.index);
            if(entries.length>=2){
              const withNotes=[...new Set([...entries,...Array.from(text.matchAll(/[（(]/gu),v=>v.index)])].sort((a,b)=>a-b);
              const options=[withNotes,entries];
              for(const points of options){
                if(points[0]!==0||points.length!==bands.length||bands.some(n=>n<5))continue;
                breaks=points.slice(1);break;
              }
            }
          }else if(cell.isHeader){
            const note=text.search(/[（(]/u);
            if(note>0&&bands.length===2)breaks=[note];
            if(note>0&&bands.length===3&&widths[1]+widths[2]>0){
              const chars=gridSegments?Array.from(gridSegments.segment(text.slice(note)),v=>v.segment):Array.from(text.slice(note));
              measure.font='100px "'+font+'","Noto Sans CJK JP",sans-serif';
              const ws=chars.map(ch=>measure.measureText(ch).width);
              const target=ws.reduce((a,b)=>a+b,0)*widths[1]/(widths[1]+widths[2]);let acc=0,off=note,best=note,diff=Infinity;
              for(let j=0;j<chars.length-1;j++){acc+=ws[j];off+=chars[j].length;const d=Math.abs(acc-target);
                if(d<diff&&!/^[、。，）)]/.test(chars[j+1])){best=off;diff=d;}}
              if(best>note&&diff<55)breaks=[note,best];
            }
          }
          if(breaks.length){
            const sorted=bands.filter(n=>n>=5).sort((a,b)=>a-b),median=sorted[Math.floor(sorted.length/2)]||12;
            raw.lineHints={text,cuts:breaks,sizes:bands.map(n=>Math.max(1,(cell.bold?n:median)*scale*.83))};return;
          }
        }
        if(!bands.length||bands.some(n=>n<5||n*scale>100))return;
        if(lines.length===1&&bands.length>=2&&bands.length<=16&&text.length<=900){
          const chars=gridSegments?Array.from(gridSegments.segment(text),p=>p.segment):Array.from(text);
          if(chars.length<bands.length*2)return;
          measure.font=(cell.bold?'bold ':'')+'100px "'+font+'","Noto Sans CJK JP",sans-serif';
          const weights=[0],offsets=[0];for(const ch of chars){weights.push(weights.at(-1)+measure.measureText(ch).width/100);offsets.push(offsets.at(-1)+ch.length);}
          const mid=bands.slice().sort((a,b)=>a-b)[Math.floor(bands.length/2)];
          const units=widths.map((v,i)=>v/(cell.bold?bands[i]:mid));
          const factor=weights.at(-1)/units.reduce((a,b)=>a+b,0);
          if(factor<.66||factor>1.32)return;
          let start=0,acc=0;const cuts=[];
          for(let i=0;i<units.length-1;i++){
            acc+=units[i]*factor;
            let best=-1,dist=Infinity;
            for(let j=start+1;j<=chars.length-(units.length-i-1);j++){
              let diff=Math.abs(weights[j]-acc);
              if(/^[、。，．・：；？！）」』】]/.test(chars[j])||/[（「『【]$/.test(chars[j-1]))diff+=.55;
              if(/[a-zA-Z0-9]$/.test(chars[j-1])&&/^[a-zA-Z0-9]/.test(chars[j]))diff+=.7;
              if(diff<dist){dist=diff;best=j;}
              if(weights[j]>acc+1.5)break;
            }
            if(dist>.54||best<0)return;cuts.push(offsets[best]);start=best;
          }
          raw.lineHints={text,cuts,sizes:bands.map(n=>(cell.bold?n:mid)*scale*.83)};return;
        }
        if(bands.length!==lines.length)return;
        const median=bands.slice().sort((a,b)=>a-b)[Math.floor(bands.length/2)];
        raw.lineHints={text,sizes:bands.map((n,i)=>Math.max(1,((i===0&&(cell.bold||/^[Ⅰ-Ⅻ0-9]{1,3}$/.test(lines[0])))?n:median)*scale*.83))};
      });
    }
    // Compare only the cell under a label. Keep the cell's original characters
    // and map UTF-16 style offsets across omitted whitespace and kana marks.
    function cellKey(s){
      let key='';
      const units=[];
      for(const m of s.matchAll(/[\uff66-\uff9d][\uff9e\uff9f]?|[\s\S]/gu)){
        const token=m[0];
        if(/^\s$/u.test(token))continue;
        // Deliberately limit compatibility folding: ① != 1 and Ⅰ != I.
        const folded=/^[\uff01-\uff60\uff61-\uff9f]/u.test(token)?token.normalize('NFKC'):token;
        units.push([m.index,m.index+token.length,key.length,key.length+folded.length]);
        key+=folded;
      }
      return {key,units};
    }
    function copyCellRuns(cell,r,match){
      for(const prop of ['spans','markers'])for(const [a,b,color,bold] of r[prop]||[]){
        let l=a,u=b;
        if(match.pos!=null){l+=match.pos;u+=match.pos;}
        else{
          const first=match.box.units.find(v=>v[1]>a),last=match.box.units.findLast(v=>v[0]<b);
          if(!first||!last||first[2]>=last[3])continue;
          l=match.cell.units.find(v=>v[3]>first[2])?.[0];
          u=match.cell.units.findLast(v=>v[2]<last[3])?.[1];
          if(!(u>l))continue;
        }
        cell[prop]=formatRange(cell[prop],l,u,color,bold);
      }
    }
    function cellMatches(t,parts,owners,partial=false){
      const shapes=parts.filter(q=>q.kind==='shape'),groups=new Map(),matches=new Map();
      for(const r of parts){
        if(r.kind!=='text'||r.mergedBy||r.vertical||!r.text.trim()||!within(r,t))continue;
        const [x,y,w,h]=r.rect;
        const o=owners[t.y.findIndex(v=>v>y+h/2)-1]?.[t.x.findIndex(v=>v>x+w/2)-1];
        if(!o)continue;
        const cell=t.cells[o.r][o.c];
        if(!cell.text)continue;
        const l=t.x[o.c],u=t.y[o.r],right=t.x[o.c+o.w],bottom=t.y[o.r+o.h];
        const dx=Math.min(3,w*.08),dy=Math.min(3,h*.08);
        if(x<l-dx||x+w>right+dx||y<u-dy||y+h>bottom+dy)continue;
        // A box around a label is not a cell background. Keep arrow, callout
        // and badge captions separate, even if the same word is in the cell.
        const independent=shapes.some(p=>{
          if(!contains(p,r))return false;
          if(!['rect','roundRect'].includes(p.preset))return true;
          const [a,b,c,d]=p.rect;
          return a>l+3||b>u+3||a+c<right-3||b+d<bottom-3;
        });
        if(independent||r.instruction||r.uncertain||!r.recognized||r.replaced||r.noMerge||
           r.readText!==r.text||r.markEdited||r.manualInk)continue;
        let g=groups.get(cell);
        if(!g){g={cell:cellKey(cell.text),boxes:[]};groups.set(cell,g);}
        const box=cellKey(r.text);
        if(!box.key)continue;
        if(box.key!==g.cell.key){
          // Keep the existing exact-substring path for an inline highlight.
          // Never extend it to approximate matches or a supplemental read.
          if(partial){
            const pos=cell.text.indexOf(r.text);
            if(pos>=0&&cell.text.indexOf(r.text,pos+1)<0)matches.set(r,{target:cell,pos});
          }
          continue;
        }
        g.boxes.push({r,box});
      }
      for(const [cell,g] of groups){
        if(g.boxes.length!==1)continue;
        const {r,box}=g.boxes[0];
        matches.set(r,{target:cell,cell:g.cell,box});
      }
      return matches;
    }
    function assign(t,parts,overwrite=false){
      const owners=gridOwners(t);
      t.consumed=[];
      const occupied=new Set(),matches=cellMatches(t,parts,owners,true);
      for(const r of parts.slice().sort((a,b)=>a.rect[1]-b.rect[1]||a.rect[0]-b.rect[0])){
        if(r.mergedBy||r.vertical||isFrame(r)||!within(r,t)||!['shape','text'].includes(r.kind))continue;
        const [x,y,w,h]=r.rect;
        if(r.kind==='shape'){
          if(['rect','roundRect'].includes(r.preset))t.consumed.push(r.id);
          continue;
        }
        const i=t.y.findIndex(v=>v>y+h/2)-1,j=t.x.findIndex(v=>v>x+w/2)-1;
        const owner=owners[i]?.[j];if(!owner)continue;
        const cell=t.cells[owner.r][owner.c];
        if(!overwrite&&cell.text&&!occupied.has(cell)){
          const match=matches.get(r);
          if(match){
            const pos=match.pos;
            if(pos!=null&&r.ink.toLowerCase()!==cell.ink.toLowerCase())
              cell.spans=formatRange(cell.spans,pos,pos+r.text.length,r.ink,r.bold||undefined);
            copyCellRuns(cell,r,match);
            t.consumed.push(r.id);
          }
          continue;
        }
        if(!occupied.has(cell)){
          cell.text='';cell.bold=r.bold;cell.ink=r.ink;cell.align=r.align;cell.size=r.size||Math.min(22,Math.max(7,fit(r)));occupied.add(cell);
        }
        const off=cell.text.length+(cell.text?1:0);
        for(const [a,b,c,bold] of r.spans||[])cell.spans=formatRange(cell.spans,off+a,off+b,c,bold);
        for(const [a,b,c] of r.markers||[])cell.markers=formatRange(cell.markers,off+a,off+b,c);
        cell.text+=(cell.text?'\n':'')+r.text;t.consumed.push(r.id);
      }
    }
    function make(spec,parts=items){
      const {x,y}=spec;
      need(x.length<=41&&y.length<=121&&x.length>1&&y.length>1,'最大120行・40列です。');
      const t={name:'表 '+(++serial),x:x.slice(),y:y.slice(),merge:spec.merge||[],line:spec.line||'#536d7a',weight:spec.weight??1,mode:'auto',consumed:[]};
      t.cells=y.slice(1).map((_,r)=>x.slice(1).map((_,c)=>sampled(t,r,c)));
      assign(t,parts);
      return t;
    }
    function reset(){
      compare.open=false;checkRows.replaceChildren();checkCol.value=checkTable.value='0';offset=0;
      evidence.length=0;screenLabels.clear();tables=[];past=[];future=[];at=row=col=serial=0;tool='';gesture=null;if(surface.style)surface.style.cursor='';note.textContent='';sync();
    }
    function importRows(parts){
      reset();panelFills(parts);
      const sets=new Map();
      for(const region of state.regions){
        if(!region.gridRow)continue;
        const id=region.gridRow.id;
        if(!sets.has(id))sets.set(id,[]);
        sets.get(id).push(region);
      }
      for(const lines of sets.values()){
        const first=lines[0].gridRow;
        const y=[lines[0].bbox[1],...lines.map(s=>s.bbox[1]+s.bbox[3])];
        const merge=lines.flatMap((v,r)=>v.gridRow.merge.map(([c,h,w])=>[r,c,h,w])).filter(([r,c,h,w])=>r+h<y.length);
        const t=make({x:first.x,y,merge,line:first.style.border},[]);
        lines.forEach((v,r)=>{
          const {cells,style,header}=v.gridRow;
          t.cells[r].forEach((cell,c)=>{
            const head=r<header;
            cell.text=cells[c];cell.isHeader=head;cell.bold=head;cell.align=head?'center':'left';
            cell.fill=(head?style.headerFill:style.fill)||cell.fill;
            cell.ink=(head?style.headerColor:style.color)||cell.ink;
          });
        });
        decoratedRow(t,parts);barBackground(t,parts,lines);assign(t,parts);sampleLineHints(t);comparisonCells(t,parts);
        lines.forEach(({gridRow:g},r)=>g.overrides?.forEach((o,c)=>Object.assign(t.cells[r][c],o)));
        tables.push(t);
      }
      findScreens(parts);sourceHints(parts);
      if(tables.length){
        panel.open=true;note.textContent=tables.length+'件の表を読み込みました。見出しと結合位置を確認してください。';
      }
      if(tables.some(isPoster))note.textContent='カード表示をオフにすると元の表を編集できます。';
      sync();
      return parts;
    }
    // A supplemental read must not reset edits, replace unrelated images or
    // absorb a label simply because the same phrase occurs in another cell.
    function supplement(lines,picture){
      need(!busy&&tables.length<24,'表は24個までです。');
      const first=lines[0].gridRow,x=first.x,y=[lines[0].bbox[1],...lines.map(r=>r.bbox[1]+r.bbox[3])];
      need(!tables.some(t=>t.x.at(-1)>x[0]+3&&x.at(-1)>t.x[0]+3&&t.y.at(-1)>y[0]+3&&y.at(-1)>t.y[0]+3),'既存の表に重なります。範囲を絞ってください。');
      const merge=lines.flatMap((l,r)=>l.gridRow.merge.map(([c,h,w])=>[r,c,h,w]));
      const before=save(),t=make({x,y,merge,line:first.style.border},[]);
      lines.forEach(({gridRow:v},r)=>t.cells[r].forEach((cell,c)=>{
        const head=r<v.header;
        Object.assign(cell,{text:v.cells[c],bold:head,isHeader:head,align:head?'center':'left',
          fill:(head?v.style.headerFill:v.style.fill)||cell.fill,ink:(head?v.style.headerColor:v.style.color)||cell.ink});
      }));
      const candidates=items.filter(q=>!owns(q));
      for(const [q,match] of cellMatches(t,candidates,gridOwners(t))){
        const cell=match.target;
        cell.bold=q.bold;cell.ink=q.ink;cell.align=q.align;
        copyCellRuns(cell,q,match);
        t.consumed.push(q.id);
      }
      if(picture&&items.includes(picture)&&picture.kind==='image')t.consumed.push(picture.id);
      sampleLineHints(t);
      tables.push(t);at=tables.length-1;row=col=0;
      try{update('指定した範囲に表を追加しました。');remember(before);sync();}
      catch(e){restore(before);update();throw e;}
    }
    function add(spec){
      const overlap=t=>t.x.at(-1)>spec.x[0]+3&&spec.x.at(-1)>t.x[0]+3&&t.y.at(-1)>spec.y[0]+3&&spec.y.at(-1)>t.y[0]+3;
      if(tables.some(overlap)||tables.length>=24)return false;
      const t=make(spec);tables.push(t);at=tables.length-1;row=col=0;
      return true;
    }
    function auto(){
      const candidates=gridScan([0,0,source.width,source.height]);
      const n=candidates.filter(add).length;
      need(n,'追加できる罫線表がありません。表の追加検出をオフにするか、文字位置からの検出をお試しください。');
      return n+'件の表を追加しました。'+(items.some(a=>a.kind==='text')?'文字の割り当てを確認してください。':'罫線のみ検出しました。文字は手入力するか、画像の読取後に表を検出してください。');
    }
    function fromWords(){
      const words=items.filter(r=>r.kind==='text'&&!r.vertical&&!owns(r));
      need(words.length>=4,'先に文字を読み取ってください。2行×2列以上が目安です。');
      function clusters(axis,tolerance){
        const bands=[];
        for(const item of words.slice().sort((a,b)=>a.rect[axis]-b.rect[axis])){
          const [p,q,w,h]=item.rect,pos=axis?q+h/2:p;
          let a=bands.find(z=>Math.abs(z.pos-pos)<=tolerance);
          if(!a){a={pos,list:[]};bands.push(a);}
          a.list.push(item);
        }
        return bands.filter(b=>b.list.length>1).sort((a,b)=>a.pos-b.pos);
      }
      const heights=words.map(a=>a.rect[3]).sort((a,b)=>a-b);
      const tol=heights[Math.floor(heights.length/2)];
      const rowsFound=clusters(1,Math.max(4,.6*tol)),columnsFound=clusters(0,Math.max(6,tol));
      const rowWords=new Set(rowsFound.flatMap(a=>a.list)),columnWords=new Set(columnsFound.flatMap(a=>a.list));
      const makeAxis=(k,max)=>{
        const groups=(k?rowsFound:columnsFound).map(a=>({list:a.list.filter(word=>(k?columnWords:rowWords).has(word))})).filter(a=>a.list.length>1);
        need(groups.length>=2,'文字の並びから行と列を特定できません。範囲を指定してください。');
        const spans=groups.map(({list})=>[Math.min(...list.map(a=>a.rect[k])),Math.max(...list.map(a=>a.rect[k]+a.rect[k+2]))]);
        return [Math.max(0,spans[0][0]-6),...spans.slice(1).map(([x],i)=>Math.round((x+spans[i][1])/2)),Math.min(max,spans.at(-1)[1]+6)];
      };
      const x=makeAxis(0,source.width),y=makeAxis(1,source.height);
      need([x,y].every(a=>a.every((p,i)=>!i||p>a[i-1])),'行と列の間隔を特定できません。範囲を指定してください。');need(add({x,y,weight:0}),'重複する表があります。');
      return '文字の位置から推定しました。見出しや表外の文字の混入を確認してください。';
    }
    function sync(){
      if(isPoster(current()||{})){const next=tables.findIndex(t=>!isPoster(t));if(next>=0){at=next;row=col=0;}}
      showCheck();
      pick.replaceChildren(...tables.map((t,i)=>E('option',{value:String(i),disabled:!!isPoster(t),text:t.name+'　'+t.cells.length+'行 × '+t.cells[0].length+'列'})));
      pick.value=String(at);undo.disabled=!past.length;redo.disabled=!future.length;
      const t=current();posterControls();
      if(!t)return;
      row=Math.min(row,t.cells.length-1);col=Math.min(col,t.cells[0].length-1);
      const root=gridOwners(t)[row][col];row=root.r;col=root.c;
      const cell=t.cells[row][col];
      rnum.value=String(row+1);cnum.value=String(col+1);rs.value=String(root.h);cs.value=String(root.w);
      hierarchyRow.hidden=outputFormat.value!=='pptx';
      hierarchy.value=cell.hierarchy||'auto';
      wrapping.value=cell.wrap||'auto';mode.value=t.mode;text.value=gridRich(t,root).text;partial.sync();fill.value=cell.fill;ink.value=cell.ink;bold.checked=cell.bold;
      border.value=t.line;weight.value=String(t.weight);size.value=String(Math.round(cell.size*10)/10);
      align.value=levelCell(cell).align;vertical.value=cell.valign;scope.value='cell';
      info.textContent='元画像 '+t.x[0]+', '+t.y[0]+' ～ '+t.x.at(-1)+', '+t.y.at(-1);
      lineStatus.textContent=t.mode==='image'?'元画像の範囲をそのまま出力します。編集した文字は反映されません。':t.mode==='shapes'?'図形と文字に分けます。Wordの本文優先では表のまま保存します。':'編集できる標準表で保存します。';
    }
    function reshape(t,axis,add){
      const edges=t[axis],i=axis==='x'?col:row,dim=axis==='x'?1:0;
      if(add){
        need(edges.length<=(dim?40:120)&&edges[i+1]-edges[i]>=2,'分割できません。幅・高さと行列数を確認してください。');
        edges.splice(i+1,0,Math.round((edges[i]+edges[i+1])/2));
        if(dim)t.cells.forEach(a=>a.splice(i+1,0,{...a[i],spans:[],markers:[],text:''}));
        else t.cells.splice(i+1,0,t.cells[i].map(a=>({...a,spans:[],markers:[],text:''})));
      }else{
        need(edges.length>2,'最後の行・列は削除できません。');
        edges.splice(i===edges.length-2?i:i+1,1);
        if(dim)t.cells.forEach(a=>a.splice(i,1));else t.cells.splice(i,1);
      }
      t.merge=t.merge.filter(m=>{
        if(add){if(m[dim]>i)m[dim]++;else if(m[dim]+m[dim+2]>i+1)m[dim+2]++;}
        else if(m[dim]>i)m[dim]--;else if(m[dim]+m[dim+2]>i)m[dim+2]--;
        return m[2]>0&&m[3]>0&&m[2]*m[3]>1;
      });
    }
    function merge(t){
      const h=Number(rs.value),w=Number(cs.value);
      need([h,w].every(v=>Number.isInteger(v)&&v>0)&&w*h>1&&row+h<t.y.length&&col+w<t.x.length,'結合する行数・列数を確認してください。');
      t.merge.push([row,col,h,w]);gridOwners(t);
      delete t.cells[row][col].levels;
    }
    function split(t){if(t.merge.some(([r,c])=>r===row&&c===col))delete t.cells[row][col].levels;t.merge=t.merge.filter(([r,c])=>r!==row||c!==col);}
    function styleCells(t,fn){
      t.cells.forEach((a,r)=>a.forEach((v,c)=>{
        if(scope.value==='all'||scope.value==='row'&&r===row||scope.value==='column'&&c===col||r===row&&c===col)fn(v);
      }));
    }
    // Optional, local-only comparison. Show one column at a time, starting
    // with the item names. Only a user's edit changes the stored cell.
    const checkTable=E('select',{id:'gridCheckTable','aria-label':'確認する表'}),checkCol=E('select',{id:'gridCheckCol','aria-label':'確認する列'});
    const checkRows=E('div',{id:'gridCheckRows'}),checkCount=E('small',{}),chunk=12;
    let offset=0,checking=false;
    const priorPage=button('CheckPrev','前へ',()=>{offset-=chunk;showCheck();});
    const nextPage=button('CheckNext','次へ',()=>{offset+=chunk;showCheck();});
    const compare=E('details',{id:'gridCheck',hidden:true},[
      E('style',{text:`    #gridCheck{font-size:13px;margin-top:8px}#gridCheck summary{font-weight:600}
    #gridCheck .checkNav{display:flex;align-items:center;gap:8px;flex-wrap:wrap;margin:8px 0}
    #gridCheck select{max-width:100%}#gridCheck button{padding:4px 12px}
    #gridCheckRows{max-height:44vh;overflow:auto;background:white;border-radius:7px}
    #gridCheck .checkRow{display:grid;grid-template-columns:42px 1fr 1fr;align-items:center;gap:8px;padding:6px;border-bottom:1px solid #d4e1e2}
    #gridCheck canvas{width:auto;max-width:100%;max-height:132px;justify-self:center}
    #gridCheck textarea{width:100%;min-width:0;min-height:46px;box-sizing:border-box;font-size:14px;line-height:1.35}
    @media(max-width:640px){#gridCheck .checkRow{grid-template-columns:34px 1fr}#gridCheck textarea{grid-column:2}}
`}),
      E('summary',{text:'元画像とセルを見比べる（任意）'}),
      E('p',{text:'元画像と読み取った文字を列ごとに表示します。違う箇所は直接修正できます。'}),
      E('div',{className:'checkNav'},[checkTable,checkCol,priorPage,checkCount,nextPage]),checkRows
    ]);
    function showCheck(){
      if(!compare.open||compare.hidden||!source||!tables.length||checking)return;
      const idx=Math.min(Number(checkTable.value)||0,tables.length-1),t=tables[idx];
      const c=Math.min(Number(checkCol.value)||0,t.cells[0].length-1);
      checkTable.replaceChildren(...tables.map((v,i)=>E('option',{text:v.name,value:String(i)})));
      checkTable.value=String(idx);checkTable.hidden=tables.length===1;
      checkCol.replaceChildren(...t.cells[0].map((v,i)=>E('option',{value:String(i),text:(i+1)+'列目　'+v.text.replace(/\s+/g,' ').slice(0,16)})));
      checkCol.value=String(c);
      const owners=gridOwners(t),roots=owners.map(v=>v[c]).filter((v,i)=>v.r===i);
      offset=Math.max(0,Math.min(offset,Math.floor((roots.length-1)/chunk)*chunk));
      priorPage.disabled=offset===0;nextPage.disabled=offset+chunk>=roots.length;
      priorPage.hidden=nextPage.hidden=roots.length<=chunk;
      checkCount.textContent=(offset+1)+'～'+Math.min(offset+chunk,roots.length)+' / '+roots.length+'セル';
      checkRows.replaceChildren();
      for(const root of roots.slice(offset,offset+chunk)){
        const {r,c:j,h,w}=root,x=t.x[j],y=t.y[r],a=t.x[j+w]-x,b=t.y[r+h]-y;
        const k=Math.min(2,1024/a,200/b),crop=canvas(Math.max(1,Math.round(a*k)),Math.max(1,Math.round(b*k)));
        ctx(crop).drawImage(source,x,y,a,b,0,0,crop.width,crop.height);
        const val=gridRich(t,root).text,id=(r+1)+'行'+(j+1)+'列';
        const field=E('textarea',{id:'checkCell'+r+'_'+j,'aria-label':id,value:val,rows:Math.min(5,Math.max(2,val.split('\n').length))});
        field.addEventListener('change',()=>{
          if(busy||tables[idx]!==t||!compare.open)return;
          checking=true;
          try{at=idx;row=r;col=j;change(()=>replaceText(t,root,field.value),'照合したセルを更新しました。');}
          finally{checking=false;}
        });
        checkRows.append(E('div',{className:'checkRow'},[E('small',{text:String(r+1)+'行'}),crop,field]));
      }
    }
    checkTable.addEventListener('change',()=>{offset=0;checkCol.value='0';showCheck();});
    checkCol.addEventListener('change',()=>{offset=0;showCheck();});
    compare.addEventListener('toggle',()=>{if(compare.open)showCheck();else checkRows.replaceChildren();});
    function replaceText(t,root,val){
      const {r,c,h,w}=root,prev=gridRich(t,root);
      for(let i=r;i<r+h;i++)for(let j=c;j<c+w;j++){
        Object.assign(t.cells[i][j],{text:'',markers:[],spans:[]});
        delete t.cells[i][j].lineHints;delete t.cells[i][j].levels;
      }
      Object.assign(t.cells[r][c],{text:val,markers:editedSpans(prev.text,val,prev.markers),spans:editedSpans(prev.text,val,prev.spans)});
    }
    function editField(node,key,get){
      node.addEventListener('change',run(()=>{
        const t=current(),before=save();
        try{
          const val=get();
          if(key==='line'||key==='weight'||key==='mode')t[key]=val;
          else if(key==='text')replaceText(t,gridOwners(t)[row][col],val);
          else styleCells(t,c=>{c[key]=val;if(key==='align')c.manualAlign=true;if(key==='bold')c.manualBold=true;if(key==='size'){delete c.lineHints;c.manualSize=true;}});
          remember(before);const prior=scope.value;sync();scope.value=prior;redraw();
        }catch(e){restore(before);sync();throw e;}
      }));
    }
    for(const [el,name] of [[hierarchy,'hierarchy'],[wrapping,'wrap'],[text,'text'],[fill,'fill'],[ink,'ink'],[border,'line'],[mode,'mode'],[align,'align'],[vertical,'valign']])editField(el,name,()=>el.value);
    editField(bold,'bold',()=>bold.checked);
    for(const [el,key,lo,hi] of [[weight,'weight',0,10],[size,'size',1,200]])editField(el,key,()=>{
      const n=Number(el.value);need(Number.isFinite(n)&&n>=lo&&n<=hi,'数値を確認してください。');return n;
    });
    pick.addEventListener('change',()=>{at=Number(pick.value);row=col=0;sync();redraw();});
    for(const el of [rnum,cnum])el.addEventListener('change',()=>{pickCell(current(),Number(rnum.value)-1,Number(cnum.value)-1);sync();redraw();});


    function release(t){
      const saved=items.filter(a=>!t.consumed.includes(a.id));
      let index=0;
      function item(rect,kind){
        let id;do{id='G'+(++index);}while(saved.some(x=>x.id===id));
        const colors=sample(ctx(source),rect);
        const v=initStyle({id,kind,rect,colors,ink:colors.ink,bold:false,text:'',align:'left',size:null},kind==='shape'?'[shape:rect]':'');
        saved.push(v);return v;
      }
      gridVisit(t,(cell,b,r,c,content)=>{
        const rect=[b.x,b.y,b.w,b.h].map(Math.round);
        Object.assign(item(rect,'shape'),{kind:'shape',preset:'rect',fill:cell.fill,line:t.line,outline:!!t.weight,weight:t.weight,transparent:false});
        if(content)Object.assign(item(rect.slice(),'text'),{text:content,spans:cell.spans,markers:cell.markers,ink:cell.ink,bold:cell.bold,align:cell.align,size:cell.size,manualInk:true});
      });
      need(saved.length<=300,'分解後に300件を超えます。「図形グリッド」で保存してください。');
      items=saved;tables.splice(at,1);at=row=col=0;
    }
    function activate(key,msg){
      need(source,'画像を開いてください。');
      tool=tool===key?'':key;gesture=null;sourceToggle.value=tool?'2':'0';
      if(surface.style)surface.style.cursor=tool?'crosshair':'';
      redraw();note.textContent=tool?msg:'選択を終了しました。';
    }
    function rescan(t){
      const [l,u,w,h]=area(t);
      const x=Math.max(l-6,0),y=Math.max(u-6,0);
      const region=[x,y,Math.min(l+w+6,source.width)-x,Math.min(u+h+6,source.height)-y].map(Math.round);
      const spec=gridScan(region)[0];need(spec,'この範囲で罫線が見つかりません。');
      const next=make(spec);next.name=t.name;next.mode=t.mode;
      if(t.x.length===next.x.length&&t.y.length===next.y.length)next.cells=t.cells;
      else {
        for(let i=0;i<t.cells.length;i++)for(let j=0;j<t.cells[i].length;j++){
          const cell=t.cells[i][j];if(!cell.text)continue;
          const r=next.y.findIndex(p=>p>(t.y[i]+t.y[i+1])/2)-1,c=next.x.findIndex(p=>p>(t.x[j]+t.x[j+1])/2)-1;
          if(!next.cells[r]?.[c])continue;
          const v=next.cells[r][c];if(!v.text.includes(cell.text))v.text+=(v.text?'\n':'')+cell.text;
        }
      }
      tables[at]=next;row=col=0;return '再検出しました。文字の配置を確認し、必要なら「元に戻す」を使ってください。';
    }
    const detail=()=>current()?gridRich(current(),gridOwners(current())[row][col]):{spans:[],slices:[]};
    const partial=colorTools('Grid',text,()=>detail().spans,spans=>change(()=>{
      for(const [cell,p,q] of detail().slices){
        cell.spans=spans.filter(([l,u])=>l<q&&u>p).map(([l,u,c,bold])=>[Math.max(l,p)-p,Math.min(u,q)-p,c,bold]);
      }
    },'選択した文字の書式を更新しました。'),()=>detail().markers,marks=>change(()=>{
      for(const [cell,p,q] of detail().slices){
        cell.markers=marks.filter(([l,u])=>l<q&&u>p).map(([l,u,c])=>[Math.max(l,p)-p,Math.min(u,q)-p,c]);
      }
    },'蛍光ペンを更新しました。'));
    const tools=E('div',{className:'gt-tools'},[
      line(pick,mode,info),lineStatus,
      line(button('Adjust','境界・セルを選択',()=>activate('move','元画像で境界線をドラッグ、またはセルをクリック。もう一度押すと終了します。')),
        edit('Rescan','罫線を再検出',rescan),edit('EvenX','列幅を均等に',t=>{t.x=sequence(t.x[0],t.x.at(-1),t.x.length-1);}),
        edit('EvenY','行高を均等に',t=>{t.y=sequence(t.y[0],t.y.at(-1),t.y.length-1);}),
        edit('Release','表を解除',release)),
      line(label('行',rnum),label('列',cnum),edit('AddRow','行＋',t=>reshape(t,'y',true)),edit('DelRow','行−',t=>reshape(t,'y',false)),edit('AddCol','列＋',t=>reshape(t,'x',true)),edit('DelCol','列−',t=>reshape(t,'x',false))),
      line(label('結合する行数',rs),label('列数',cs),edit('Merge','結合',merge),edit('Split','分割',split)),
      text,E('small',{text:'Enterで同じセル内に改行します。空行も保存されます。'}),partial.fields,
      E('details',{},[E('summary',{text:'セルの書式・表の罫線'}),line(scope,label('セル内の改行',wrapping),label('背景',fill),label('文字',ink),label('pt',size),label('太字',bold),align,vertical),
        hierarchyRow,line(label('罫線',border),label('太さ（0で非表示）',weight))])
    ]);
    // Only the PPTX view changes. Keep the complete grid for Excel and undo.
    const cardsOn=field('PosterCards','checkbox','1',{checked:true});
    const screensOn=field('PosterScreens','checkbox','1',{checked:true});
    const cardsRow=label('図解の表を個別のカードとして配置',cardsOn);
    const screensRow=label('端末画面の小さな文字は画像に残す',screensOn);
    const screenLabels=new Map();
        // Image evidence can add editable objects to the PPTX view. Never mutate
    // raw answers, user edits, or the underlying workbook.
    const restoreOn=field('SourceHints','checkbox','1',{checked:true});
    const restoreRow=label('原画像から確認できるチェック印・見出し帯・枠内の図版を補う',restoreOn);
    const evidence=[];
    function extra(parts,id,rect,style,text='',props={}){
      while(parts.some(p=>p.id===id))id+='x';
      const r={id,rect,colors:sample(ctx(source),rect),kind:'text',recognized:false,
        text,readText:text,ink:'#ffffff',initialInk:'#ffffff',align:'center',size:null,...props};
      initStyle(r,style);parts.push(r);return r;
    }
    // Require two arms that meet low in the box, a longer upstroke on
    // the right and almost no foreground off the strokes. Exclude the
    // outside frame. A uniform square, cross, circle or dash isn't a tick.
    function inspectTick(rect){
      const [x,y,w,h]=rect,d=ctx(source).getImageData(x,y,w,h).data;
      const cols=[],px=[];let dark=0,n=0;
      for(let i=0;i<w;i++){
        const col=[];
        for(let j=0;j<h;j++){
          const u=(i+.5)/w,v=(j+.5)/h;
          if(u<.13||u>.87||v<.13||v>.87)continue;
          const k=(j*w+i)*4;n++;
          if(d[k+3]<240)continue;
          const a=Math.min(d[k],d[k+1],d[k+2]);
          if(a<115)dark++;
          if(a>=165){px.push([u,v]);col.push(v);}
        }
        if(col.length)cols.push([(i+.5)/w,col.reduce((s,v)=>s+v,0)/col.length]);
      }
      if(dark<.46*n||px.length<.048*n)return 0;
      if(px.length>.39*n||cols.length<5)return -1;
      const [l,a]=cols[0],[r,b]=cols.at(-1);
      const [m,c]=cols.reduce((v,u)=>u[1]>v[1]?u:v);
      if(r-l<.33||m-l<.08||r-m<.16||m<.29||m>.61||c<.55||a<.3||b>.43||
         c-a<.095||c-b<.27||a-b<.077||cols.length<(r-l)*w*.84)return -1;
      const err=px.filter(([u,v])=>{
        const [i,j]=u<m?[l,a]:[r,b];
        return Math.abs((m-i)*(v-j)-(c-j)*(u-i))/Math.hypot(m-i,c-j)>.097;
      }).length;
      return err<=.095*px.length?1:-1;
    }
    // If a read contains no photographs, a plain empty rectangular frame can
    // be a missed illustration. Never rasterise any recognised content.
    function emptyFrames(parts,shapes,labels){
      if(parts.some(q=>q.kind==='image'||q.kind==='keep')||tables.length||!labels.length)return;
      let tries=0;
      const W=source.width,H=source.height;
      for(const p of shapes){
        const [x,y,w,h]=p.rect;
        if(!p.recognized||p.text?.trim()||p.paintEdited||p.gradient||p.preset!=='rect'||!p.outline||
           w<94||h<80||w*h<W*H*.035||w*h>W*H*.28||w/h>3.4||h/w>2.4)continue;
        const inside=q=>{const [a,b,u,v]=q.rect;return a+u/2>=x&&a+u/2<x+w&&b+v/2>=y&&b+v/2<y+h;};
        if(parts.some(q=>q!==p&&inside(q)&&!contains(q,p)))continue;
        const nearby=shapes.filter(q=>q!==p&&!contains(q,p)&&intersection(q.rect,p.rect));
        if(nearby.some(q=>!['roundRect','rect'].includes(q.preset)||!q.text?.trim()||
          !labels.some(l=>contains(q,l))||q.rect[2]*q.rect[3]>w*h*.46))continue;
        if(labels.some(q=>intersection(q.rect,p.rect)&&!nearby.some(a=>contains(a,q))))continue;
        if(++tries>12)break;
        const thumb=canvas(96,72),g=ctx(thumb);
        g.drawImage(source,x,y,w,h,0,0,96,72);
        const d=g.getImageData(0,0,96,72).data,colors=new Set(),tiles=new Uint16Array(12);
        let edges=0;
        for(let j=5;j<67;j++)for(let i=6;i<90;i++){
          if(nearby.some(q=>{const [a,b,u,v]=q.rect;return x+w*i/96>=a&&x+w*i/96<a+u&&y+h*j/72>=b&&y+h*j/72<b+v;}))continue;
          const k=4*(j*96+i);
          if(d[k+3]<245)continue;
          colors.add((d[k]>>4)*256+(d[k+1]>>4)*16+(d[k+2]>>4));
          if(Math.abs(d[k+1]-d[k-3])+Math.abs(d[k+1]-d[k-383])>55){
            edges++;tiles[Math.floor(i/24)+4*Math.floor(j/24)]++;
          }
        }
        if(colors.size<95||edges<430||tiles.filter(n=>n>30).length<6)continue;
        const pic=extra(parts,'Photo'+p.id,[x+2,y+2,w-4,h-4],'[visual]','',
          {kind:'image',sourceHint:'picture',frontNotes:nearby.map(q=>q.id)});
        evidence.push({pic});
      }
    }
    function sourceHints(parts){
      evidence.length=0;
      if(!state.bound||state.analysisReuse)return;
      const W=source.width,H=source.height;
      const labels=parts.filter(p=>p.kind==='text'&&p.text.trim()&&!p.mergedBy);
      const shapes=parts.filter(p=>p.kind==='shape'&&!p.transparent);
      emptyFrames(parts,shapes,labels);
      let scanned=0;
      for(const p of shapes){
        const [x,y,w,h]=p.rect;
        if(!p.recognized||p.paintEdited||!['rect','roundRect'].includes(p.preset)||
           w<14||w>95||w/h<.79||w/h>1.24||h>H*.105||onTable(p))continue;
        if(labels.some(q=>{const [a,b,u,v]=q.rect;return a<x+w&&b<y+h&&a+u>x&&b+v>y;}))continue;
        if(!labels.some(q=>{const [a,b,u,v]=q.rect;return a>=x+w&&a<x+w*3.1&&Math.abs(b+v/2-y-h/2)<h*.5&&v<h*1.9;}))continue;
        if(++scanned>200)break;
        const kind=inspectTick(p.rect);
        if(kind<0){evidence.push({doubt:p});continue;}
        if(kind>0){
          const dx=Math.round(w*.105),dy=Math.round(h*.055);
          const mark=extra(parts,'Check'+p.id,[x+dx,y+dy,w-2*dx,h-2*dy],'#FFFFFF','✓',{sourceHint:'check',bold:true});
          evidence.push({mark});labels.push(mark);
        }
      }
      // Read a dark header from both its upper margin and its lower edge.
      // Use only a solid band attached to the top of the image. Stop short
      // of uncovered, differently coloured text on the right.
      const light=labels.filter(p=>p.recognized&&!p.replaced&&!p.manualInk&&
        Math.min(...rgbParts(p.ink))>212&&p.rect[1]<H*.15&&p.rect[2]>W*.23);
      const title=light.find(p=>p.rect[0]<W*.25&&p.rect[1]<H*.06&&p.rect[3]>H*.025);
      if(!title||W<150||H<100||[...shapes,...parts.filter(p=>p.kind==='image')].some(p=>contains(p,title)))return;
      const g=ctx(source),nw=200,nh=96,c=canvas(nw,nh),cg=ctx(c);
      cg.drawImage(source,0,0,W,H*.3,0,0,nw,nh);
      const data=cg.getImageData(0,0,nw,nh).data;
      const color=(i,j)=>{const k=(j*nw+i)*4;return data[k+3]<240?[255,255,255]:[data[k],data[k+1],data[k+2]];};
      const ref=dominant(Array.from({length:nw},(_,i)=>color(i,0)));
      if(Math.max(...ref)>218||ref.reduce((s,v)=>s+v,0)>380)return;
      const dark=(i,j)=>distance(color(i,j),ref)<57;
      let end=0;
      for(;end<nh;end++){
        let hits=0;for(let i=0;i<nw;i++)if(dark(i,end))hits++;
        if(hits<nw*.29&&!dark(1,end))break;
      }
      if(end<10||end>nh-4||![0,end-2].every(j=>{
        let hits=0;for(let i=0;i<nw;i++)if(dark(i,j))hits++;
        return hits>=.76*nw;
      }))return;
      const h=Math.round(H*.3*end/nh);
      if(title.rect[1]+title.rect[3]>h+2)return;
      let w=W;
      for(const q of labels){
        const [x,y,u,v]=q.rect;
        if(y+v/2>=h||Math.min(...rgbParts(q.ink))>180||shapes.some(a=>contains(a,q)))continue;
        if(x<title.rect[0]+title.rect[2]+3)return;
        w=Math.min(w,Math.floor(x-W*.016));
      }
      const band=extra(parts,'HeaderBand',[0,0,w,h],'[shape:rect] fill='+hex(ref)+' fixedFill line=none','',{sourceHint:'band'});
      band.layer='back';evidence.push({band});
    }
    function hints(){
      if(!posterMode())return [];
      const out=[],count=evidence.filter(q=>q.mark&&items.includes(q.mark)&&q.mark.kind==='text'&&q.mark.text==='✓').length;
      if(count&&restoreOn.checked)out.push('原画像からチェック印を'+count+'個補いました。原本と照合してください。');
      if(evidence.some(q=>q.doubt))out.push('小さな枠内に記号の候補があります。チェックの有無を原本で確認してください。');
      if(restoreOn.checked&&evidence.some(q=>q.pic))out.push('空の枠内に図版の候補を検出し、原画像から切り出しました。範囲を確認してください。');
      if(restoreOn.checked&&evidence.some(q=>q.band))out.push('原画像の色から見出しの背景を補いました。');
      for(const t of tables)if(isPoster(t)){
        if(t.punctuation)out.push('表と文字枠で句読点が異なります。文字枠の表記を使用しました。');
        if(t.recoveredTitles)out.push('個別の文字枠がなかった見出しを表から補いました。');
        if(t.residual?.length)out.push('照合できなかったカードはセルを残しています。内容を確認してください。');
      }
      return out;
    }

    const posterMode=()=>outputFormat.value==='pptx'&&state.bound&&!state.analysisReuse;
    const isPoster=t=>t.poster&&cardsOn.checked&&posterMode()&&t.mode==='auto';
    function posterControls(){
      restoreRow.hidden=!posterMode()||!evidence.some(q=>q.mark||q.band||q.pic);
      cardsRow.hidden=!posterMode()||!tables.some(t=>t.poster);
      screensRow.hidden=!posterMode()||!screenLabels.size;
      tools.hidden=!current()||!!isPoster(current());
      posterInfo.textContent=[cardsRow.hidden?'':tables.filter(isPoster).length+'件の表をカード表示',
        screensRow.hidden?'':[...screenLabels.keys()].filter(screenOnly).length+'個の文字枠を図版に統合'].filter(Boolean).join(' ／ ');
    }
    const posterInfo=E('small',{id:'gridPosterInfo'});
    for(const box of [cardsOn,screensOn,restoreOn])box.addEventListener('change',()=>update());
    // A cell is covered only by complete, local labels in reading order.
    // An extra callout is fine. Never reuse one label to cover two occurrences.
    function decoratedRow(t,parts){
      if(!state.bound||state.analysisReuse||t.y.length!==2||t.x.length<4||t.merge.length||
         t.cells[0].some(c=>c.isHeader||!c.text.trim()))return;
      const [top,end]=t.y,H=end-top,bands=[],residual=[],titles=[];
      for(let j=0;j<t.x.length-1;j++){
        const L=t.x[j],R=t.x[j+1],W=R-L;
        const local=parts.filter(r=>within(r,t)&&r.rect[0]+r.rect[2]/2>=L&&r.rect[0]+r.rect[2]/2<R);
        const band=local.find(r=>{
          const [x,y,w,h]=r.rect;
          return r.kind==='shape'&&!r.transparent&&['rect','roundRect','round2SameRect'].includes(r.preset)&&
            Math.abs(y-top)<=Math.max(5,.06*H)&&w>=.77*W&&w<=1.1*W&&h>=.08*H&&h<.5*H;
        });
        if(!band||!local.some(r=>r.kind==='image'||r.kind==='shape'&&r.preset==='ellipse'))return;
        const labels=local.filter(r=>r.kind==='text'&&!r.uncertain&&!r.mergedBy&&!r.vertical&&r.rect[2]<=W*1.05&&r.text.trim())
          .sort((a,b)=>a.rect[1]-b.rect[1]||a.rect[0]-b.rect[0]);
        if(labels.length<2||labels.length>100||!labels.some(r=>contains(band,r))||
           !labels.some(r=>r.rect[1]>=band.rect[1]+band.rect[3]-2))return;
        const raw=t.cells[0][j].text,goal=cellKey(raw).key;
        const match=(value,fold=false)=>{
          const norm=v=>fold?v.replace(/[。、]/gu,'、'):v;
          const target=norm(value),ends=new Map([[0,0]]);
          for(const r of labels){
            const k=norm(cellKey(r.text).key);
            for(const [n,count] of [...ends])if(k&&target.startsWith(k,n))ends.set(n+k.length,Math.max(count+1,ends.get(n+k.length)||0));
          }
          return ends.get(target.length)>=2;
        };
        if(!match(goal)){
          // Japanese comma/period only. Never fold digits, symbols, negation or units.
          if(goal.length>=12&&match(goal,true))t.punctuation=true;
          else{
            const head=raw.split('\n')[0].trim().match(/^([0-9０-９]{1,2})[ 　 ]+([^\n]{1,30})$/u);
            const line=labels.filter(q=>contains(band,q));
            const num=line[0],right=num&&num.rect[0]+num.rect[2];
            if(head&&raw.includes('\n')&&line.length===1&&num.text.trim()===head[1]&&right<L+W*.4&&
               match(cellKey(head[1]+raw.slice(raw.indexOf('\n'))).key)){
              // A missing title is reconstructed only from the same numbered cell.
              const [x,y,w,h]=band.rect,start=Math.ceil(right+.06*W);
              if(start<x||x+w-start<h)return;
              titles.push({num,rect:[start,y+Math.round(h*.14),Math.floor(x+w-start-3),Math.round(h*.72)],text:head[2]});
            }else{
              // Preserve the unmatched cell as its own native table. Suppress only
              // unedited local runs found in order; other objects stay independent.
              const ids=[];let pos=0;
              for(const q of labels){
                const k=cellKey(q.text).key,at=goal.indexOf(k,pos);
                if(!k||at<0||q.replaced||q.instruction||!q.recognized||q.manualInk||q.emphasis)continue;
                ids.push(q.id);pos=at+k.length;
              }
              residual.push({j,ids});continue;
            }
          }
        }
        bands.push(band);
      }
      if(bands.length<2||bands.length<=residual.length)return;
      t.poster=true;t.residual=residual;t.recoveredTitles=titles.length;
      for(const {num,rect,text} of titles){
        const [x,y,w,h]=rect;
        const data=ctx(source).getImageData(x,y,w,h).data;let lights=0,darks=0;
        for(let i=0;i<data.length;i+=4){
          if(Math.min(data[i],data[i+1],data[i+2])>237)lights++;
          if(Math.max(data[i],data[i+1],data[i+2])<116)darks++;
        }
        const ink=darks>lights?'#172331':'#ffffff';
        extra(parts,'Heading'+num.id,rect,ink,text,{posterBase:t.name,bold:true,align:'left',ink,initialInk:ink});
      }
      for(const band of bands){
        const [x,y,w,h]=band.rect,rect=[x,y,w,end-y];
        if(parts.some(r=>r.kind==='shape'&&['rect','roundRect','round2SameRect'].includes(r.preset)&&
          Math.abs(r.rect[0]-x)<.1*w&&Math.abs(r.rect[2]-w)<.15*w&&r.rect[1]<=y+h+5&&r.rect[1]+r.rect[3]>=end-.12*H))continue;
        // No body rectangle survived the read. Use a flat local colour only.
        if(w<30||end-y-h<20||w*(end-y)>1500000)continue;
        const g=ctx(source),pixels=[];
        for(const u of [x+Math.round(.045*w),x+w-Math.round(.045*w)]){
          const data=g.getImageData(u,y+h+4,1,end-y-h-10).data;
          for(let i=0;i<data.length;i+=4)if(data[i+3]>245)pixels.push([data[i],data[i+1],data[i+2]]);
        }
        if(!pixels.length)continue;
        const bg=dominant(pixels);
        if(pixels.filter(p=>distance(p,bg)<28).length<pixels.length*.48)continue;
        let id='Panel'+band.id;while(parts.some(r=>r.id===id))id+='x';
        const base={id,kind:'shape',rect,recognized:false,posterBase:t.name,colors:sample(g,rect),text:'',readText:'',ink:'#111111',align:'center',size:null};
        initStyle(base,'[shape:roundRect] fill='+hex(bg)+' fixedFill line=none radius='+Math.round(.065*Math.min(w,end-y)));
        parts.push(base);
      }
    }
    function screenOnly(r){
      const p=screenLabels.get(r);
      return !!p&&screensOn.checked&&posterMode()&&r.kind==='text'&&r.text===r.readText&&!r.manualInk&&
        p.kind==='image'&&items.includes(p)&&contains(p,r)&&!p.cropStart&&!p.unknownTag;
    }
    function findScreens(parts){
      screenLabels.clear();
      if(!state.bound||state.analysisReuse)return;
      const labels=parts.filter(r=>r.kind==='text'&&r.recognized&&!r.mergedBy&&!r.replaced&&!r.uncertain&&!r.instruction&&
        !r.vertical&&!r.text.includes('□')&&r.text.trim()&&r.text===r.readText);
      for(const pic of parts){
        const [x,y,w,h]=pic.rect;
        if(pic.kind!=='image'||pic.unknownTag||!pic.recognized||w*h<source.width*source.height*.018||w*h>source.width*source.height*.35)continue;
        const inside=labels.filter(r=>{
          const [a,b,u,v]=r.rect;
          return a>=x&&b>=y&&a+u<=x+w&&b+v<=y+h&&u<w*.92&&v<h*.28;
        });
        if(!inside.length||inside.length>16)continue;
        for(const r of inside){
          const [a,b,u,v]=r.rect;
          if(u*v>90000||u<.26*w||v<10)continue;
          const tags=(r.text.match(/[#＃]/g)||[]).length>=4&&r.text.includes('\n')&&b>y+h*.65;
          const twin=inside.some(q=>q!==r&&q.text===r.text&&Math.abs(q.rect[0]-a)<u*.09&&Math.abs(q.rect[1]-b)<v*.12);
          const caption=twin&&r.text.includes('\n')&&Math.min(...rgbParts(r.initialInk))>205&&b>=y+.18*h&&b<y+.65*h;
          if(!tags&&!caption||parts.some(p=>p.kind==='shape'&&contains(p,r)&&p.rect[2]*p.rect[3]<w*h))continue;
          // Require a textured photographic host and strong local ink evidence.
          const patch=canvas(80,60),pg=ctx(patch);pg.drawImage(source,x,y,w,h,0,0,80,60);
          const pixels=pg.getImageData(0,0,80,60).data,bins=new Set();
          for(let k=0;k<pixels.length;k+=4)bins.add((pixels[k]>>5)*64+(pixels[k+1]>>5)*8+(pixels[k+2]>>5));
          if(bins.size<38)continue;
          const data=ctx(source).getImageData(a,b,u,v).data,ink=rgbParts(r.initialInk),rows=new Set(),columns=new Set();
          let hits=0;
          for(let i=0;i<data.length;i+=4){
            if(Math.hypot(data[i]-ink[0],data[i+1]-ink[1],data[i+2]-ink[2])>85)continue;
            hits++;rows.add(Math.floor(i/4/u*6/v));columns.add(Math.floor((i/4%u)*8/u));
          }
          if(rows.size>=4&&columns.size>=6&&hits>u*v*.026&&hits<u*v*.49)screenLabels.set(r,pic);
        }
        if(inside.length<3)continue;
        const top=inside.filter(r=>r.rect[1]<y+.22*h&&r.rect[3]<.11*h);
        const tags=inside.filter(r=>r.rect[1]>y+h*.62&&(r.text.match(/[#＃]/g)||[]).length>=2);
        const nav=inside.filter(r=>r.rect[1]>y+h*.68&&r.rect[3]<h*.10&&r.rect[2]<w*.26);
        const row=nav.filter(r=>nav.filter(q=>Math.abs(q.rect[1]-r.rect[1])<.04*h).length>=3);
        if(!top.length||tags.length<2&&row.length<3)continue;
        const candidates=[...top,...(tags.length>=2?tags:row)];
        if(row.length>=3)candidates.push(...inside.filter(r=>r.rect[1]>y+h*.22&&r.rect[1]<y+h*.6&&r.text.includes('\n')&&Math.min(...rgbParts(r.initialInk))>205));
        for(const r of candidates){
          if(parts.some(q=>q!==pic&&['image','shape'].includes(q.kind)&&contains(q,r)&&q.rect[2]*q.rect[3]<w*h&&!contains(q,pic)))continue;
          const [a,b,u,v]=r.rect;
          if(u*v>90000)continue;
          const data=ctx(source).getImageData(a,b,u,v).data,ink=rgbParts(r.initialInk);
          let hits=0,contrast=0;const bins=new Set();
          for(let i=0;i<data.length;i+=4){
            const delta=Math.hypot(data[i]-ink[0],data[i+1]-ink[1],data[i+2]-ink[2]);
            if(delta<83&&data[i+3]>245){hits++;bins.add(Math.floor((i/4%u)*6/u));}
            if(delta>125)contrast++;
          }
          if(hits>u*v*.035&&hits<u*v*.48&&contrast>u*v*.32&&bins.size>=4)screenLabels.set(r,pic);
        }
      }
    }
    const panel=E('details',{id:'gridPanel'},[
      E('style',{text:`#gridPanel{font-size:13px;background:#f1f7f7;color:#1c4149;border:1px solid #cfdfde;border-radius:9px;margin:6px 0;padding:7px 10px}
        #gridPanel summary{font-weight:700;cursor:pointer}#gridPanel .gt-row,#gridPanel label{display:flex;gap:5px;align-items:center;flex-wrap:wrap;margin:3px 0}
        #gridPanel button,#gridPanel input,#gridPanel select{width:auto;max-width:100%;font:inherit;margin:0;padding:4px 7px;border:1px solid #b6cbcf;border-radius:6px;background:white;color:#193f4c}
        #gridPanel button:hover{background:#d9eeeb}#gridPanel #gridAuto,#gridPanel #gridDraw{background:#176557;color:white}
        #gridPanel [type=number]{width:58px}#gridPanel [type=color]{width:36px;height:27px;padding:2px}
        #gridPanel textarea{width:100%;height:44px;min-height:38px;padding:5px;box-sizing:border-box;font-size:14px}#gridPanel small,#gridNote{font-size:12px;color:#265563}
        #gridPanel .gt-tools{border-top:1px solid #bbd4d3;margin-top:5px;padding-top:4px}#gridPanel [hidden]{display:none!important}`}),
      E('summary',{text:'表・グリッド　検出と編集'}),
      line(edit('Auto','表を自動検出',auto),edit('Words','文字で整列',fromWords),undo,redo),
      line(label('行数',rows),label('列数',cols),button('Draw','表を囲む',()=>activate('draw','元画像で表の左上から右下までドラッグしてください。')),
        button('Cancel','選択終了',()=>{tool='';gesture=null;update('選択を終了しました。');})),
      cardsRow,screensRow,restoreRow,posterInfo,note,tools]);
    panel.addEventListener('toggle',()=>{if(!panel.open&&tool){gesture=null;tool='';sourceToggle.value='0';if(surface.style)surface.style.cursor='';redraw();}});
    function pointer(stage,e){
      if(!tool||!source)return false;
      if(busy)return true;
      const box=surface.getBoundingClientRect();
      const pos=[Math.min(source.width,Math.max(0,Math.round((e.clientX-box.left)*source.width/box.width))),Math.min(source.height,Math.max(0,Math.round((e.clientY-box.top)*source.height/box.height)))];
      if(stage==='down'){
        if(e.button!==0)return true;
        const t=current();gesture={pos,last:pos,id:e.pointerId};
        if(tool==='move'&&t){
          let best=9;
          for(const [k,name] of ['x','y'].entries()){
            t[name].forEach((a,i)=>{
              const dist=Math.abs(a-pos[k])*(k?box.height/source.height:box.width/source.width);
              if(dist<best){best=dist;Object.assign(gesture,{name,i,k});}
            });
          }
        }
        surface.setPointerCapture?.(e.pointerId);e.preventDefault();return true;
      }
      if(!gesture||gesture.id!==e.pointerId)return true;
      if(stage==='cancel'){gesture=null;redraw();return true;}
      gesture.last=pos;
      if(stage==='move'){redraw();return true;}
      const a=gesture;gesture=null;
      if(tool==='draw'){
        const x0=Math.min(pos[0],a.pos[0]),x1=Math.max(pos[0],a.pos[0]),y0=Math.min(pos[1],a.pos[1]),y1=Math.max(pos[1],a.pos[1]);
        change(()=>{
          need(+cols.value<=40,'列数は40までです。');
          need(add({x:sequence(x0,x1,+cols.value),y:sequence(y0,y1,+rows.value)}),'表が重複しています。');
          return '表を追加しました。文字はセルを選んで修正できます。';
        });
      }else if(a.name){
        change(()=>{
          const arr=current()[a.name],i=a.i,v=pos[a.k];
          need((!i||v>arr[i-1])&&(i===arr.length-1||v<arr[i+1]),'隣の境界を越えられません。');arr[i]=v;
        },'境界を移動しました。');
        if(!tool)activate('move',note.textContent);
      }else{
        const i=tables.findIndex(t=>pos[0]>=t.x[0]&&pos[0]<t.x.at(-1)&&pos[1]>=t.y[0]&&pos[1]<t.y.at(-1));
        if(i>=0){
          at=i;const t=current();
          pickCell(t,t.y.findIndex(v=>v>pos[1])-1,t.x.findIndex(v=>v>pos[0])-1);sync();redraw();
        }
      }
      return true;
    }
    let lastFormat;
    function syncFormat(){
      if(evidence.length||tables.some(t=>t.poster)||screenLabels.size){
        if(lastFormat!==outputFormat.value){lastFormat=outputFormat.value;sync();}
        else posterControls();
      }
      const hidden=outputFormat.value!=='pptx';
      if(hierarchyRow.hidden===hidden)return;
      hierarchyRow.hidden=hidden;
      const cell=current()?.cells[row]?.[col];
      if(cell)align.value=levelCell(cell).align;
    }
    function levelCell(c){
      const h=c.levels;
      if(!h||c.text!==h.text||c.hierarchy==='off'||outputFormat.value!=='pptx'||state.analysisReuse)return c;
      if(h.recovered&&c.wrap==='fixed')return c;
      return {...c,align:h.label&&!c.manualAlign?'center':c.align,lineHints:c.manualSize?{text:h.text,cuts:h.cuts}:h};
    }
    function toPage(t,sheet=false){
      const cells=!sheet&&barCells.size?t.cells.map(row=>row.map(c=>barCells.has(c)?{...c,text:'',spans:[],markers:[]}:c)):t.cells;
      const formatted=sheet||outputFormat.value!=='pptx'?cells:cells.map(row=>row.map(levelCell));
      return {...t,cells:formatted,x:t.x.map(x=>x*scale),y:t.y.map(y=>y*height/source.height)};
    }
    function visibleTables(){
      return tables.flatMap(t=>!isPoster(t)?[t]:(t.residual||[]).map(({j})=>({
        ...t,name:t.name+'-'+(j+1),x:t.x.slice(j,j+2),cells:[[t.cells[0][j]]],poster:false,residual:[],merge:[]
      })));
    }
    function paint(g){
      for(const raw of visibleTables()){
        const t=toPage(raw),box=coords({rect:area(raw)});
        if(t.mode==='image'){g.drawImage(source,...area(raw),box.x,box.y,box.w,box.h);continue;}
        gridVisit(t,(cell,b,r,c,value)=>{
          g.fillStyle=cell.fill;g.fillRect(b.x,b.y,b.w,b.h);
          if(t.weight){g.strokeStyle=t.line;g.lineWidth=t.weight;g.strokeRect(b.x,b.y,b.w,b.h);}
          if(!value||sourceToggle.value!=='0')return;
          const lines=gridLayout(cell,b,value),total=lines.reduce((sum,v)=>sum+v.pitch*4/3,0);
          let top=cell.valign==='top'?b.y+1:cell.valign==='bottom'?b.y+b.h-total-1:b.y+(b.h-total)/2;
          g.textBaseline='middle';g.textAlign=cell.align;
          const x=cell.align==='left'?b.x+gridPadding(b):cell.align==='right'?b.x+b.w-gridPadding(b):b.x+b.w/2;
          for(const v of lines){
            let text='';const spans=[],markers=[];
            for(const [str,ink,bold,mark] of v.seq){const l=text.length;text+=str;if(mark)markers.push([l,text.length,mark]);if(str&&(ink!==cell.ink||bold))spans.push([l,text.length,ink,bold]);}
            g.font=(cell.bold?'bold ':'')+v.size*4/3+'px "'+(v.face||font)+'",'+(v.face?'"Noto Serif CJK JP",serif':'"Noto Sans CJK JP",sans-serif');
            drawRich(g,{text,spans,markers},cell.ink,x,top+v.pitch*2/3,v.pitch*4/3,Math.max(1,b.w-2*gridPadding(b)));top+=v.pitch*4/3;
          }
        });
      }
    }
    function overlay(g){
      if(!tool||sourceToggle.value!=='2')return;
      g.save();g.lineWidth=2;g.strokeStyle='#e25204';g.fillStyle='rgba(18,149,143,.24)';
      if(tool==='move'&&current()){
        const t=toPage(current());
        gridVisit(t,(_,b,r,c)=>{g.strokeRect(b.x,b.y,b.w,b.h);if(r===row&&c===col)g.fillRect(b.x,b.y,b.w,b.h);});
      }
      if(gesture){
        const {pos,last,k}=gesture;
        if(tool==='draw')g.strokeRect(pos[0]*scale,pos[1]*scale,(last[0]-pos[0])*scale,(last[1]-pos[1])*scale);
        else if(k!=null){g.strokeStyle='#007a74';g.strokeRect(k?0:last[0]*scale,k?last[1]*scale:0,k?960:1,k?1:height);}
      }
      g.restore();
    }
    function clearBase(g){
      for(const t of visibleTables()){const [x,y,w,h]=area(t);g.fillStyle='#ffffff';g.fillRect(x-1,y-1,w+2,h+2);}
    }
    async function collect(assets,layers){
      for(const [i,t] of tables.entries())if(t.mode==='image'){
        const rect=area(t),c=canvas(Math.max(1,Math.round(rect[2])),Math.max(1,Math.round(rect[3])));
        ctx(c).drawImage(source,...rect,0,0,c.width,c.height);
        const a={name:t.name,file:'table-'+(i+1)+'.png',...coords({rect}),bytes:await png(c)};
        assets.push(a);if(layers)layers.push(a);
      }
      return visibleTables().filter(t=>t.mode!=='image').map(t=>{const {consumed,...data}=toPage(t);return copy(data);});
    }
    sync();
    return {auto,fromWords,panel,compare,hints,syncFormat,reset,importRows,supplement,revision:()=>past.at(-1),undo:()=>undo.click(),overlaps:([x,y,w,h])=>tables.some(t=>t.x.at(-1)>x+3&&x+w>t.x[0]+3&&t.y.at(-1)>y+3&&y+h>t.y[0]+3),prepareBars,barShapes,barLabels,paintBarLabels,owns,onTable,tip,pointer,overlay,paint,clearBase,collect,sheetTables:()=>tables.map(t=>{const {consumed,...data}=toPage(t,true);return copy(data);}),get count(){return tables.reduce((n,t)=>n+(isPoster(t)?t.residual?.length||0:1),0);},get active(){return !!tool;}};
  }



  const ctx=c=>c.getContext('2d',{willReadFrequently:true});
  async function png(c){
    if(c.toBuffer)return new Uint8Array(c.toBuffer('image/png'));
    const b=await new Promise(res=>c.toBlob(res,'image/png'));
    need(b,'画像を処理できません。元画像の解像度を下げてください。');
    return new Uint8Array(await b.arrayBuffer());
  }
  const hex=rgb=>'#'+rgb.map(n=>Math.round(n).toString(16).padStart(2,'0')).join('');
  const distance=(a,b)=>Math.hypot(a[0]-b[0],a[1]-b[1],a[2]-b[2]);
  // Compare the colour inside the text box to a separate ring outside it.
  // The two colours can be very different for a title on a coloured band.
  function dominant(pixels){
    const counts=new Map();let best=[0,0,0,0];
    for(const p of pixels){
      const k=(p[0]>>4)*256+(p[1]>>4)*16+(p[2]>>4),c=counts.get(k)||[0,0,0,0];
      if(!c[3])counts.set(k,c);
      for(let i=0;i<3;i++)c[i]+=p[i];c[3]++;
      if(c[3]>best[3])best=c;
    }
    return best.slice(0,3).map(n=>n/Math.max(1,best[3]));
  }
  function sample(g,[x,y,w,h]){
    const l=Math.max(x-3,0),t=Math.max(y-3,0);
    const width=Math.min(x+w+3,g.canvas.width)-l,height=Math.min(y+h+3,g.canvas.height)-t;
    const data=g.getImageData(l,t,width,height).data;
    const pixel=(a,b)=>{const j=4*((y-t+b)*width+x-l+a);return [data[j],data[j+1],data[j+2]];};
    const border=[],inside=[],inner=[],edges=[];
    const sx=Math.min(3,x-l),sy=Math.min(3,y-t);
    for(let i=0;i<w;i++){
      if(sy)border.push(pixel(i,-sy));
      if(y+h<t+height)border.push(pixel(i,t+height-1-y));
    }
    for(let i=0;i<h;i++){
      if(sx)border.push(pixel(-sx,i));
      if(x+w<l+width)border.push(pixel(l+width-1-x,i));
    }
    const step=Math.max(1,Math.ceil(Math.sqrt(w*h/36000)));
    for(let b=0;b<h;b+=step)for(let a=0;a<w;a+=step){
      const p=pixel(a,b);inside.push(p);
      if(a>=.16*w&&a<.84*w&&b>=.18*h&&b<.82*h)inner.push(p);
    }
    for(let i=0;i<40;i++){
      const u=Math.floor((.23+.54*i/40)*w),v=Math.floor((.23+.54*i/40)*h);
      edges.push(pixel(0,v),pixel(w-1,v),pixel(u,0),pixel(u,h-1));
    }
    const outer=dominant(border.length?border:edges),mid=dominant(inside);
    const share=(ps,c,tol=24)=>ps.filter(p=>distance(p,c)<tol).length/ps.length;
    const bg=share(inside,mid)>.32||share(inside,outer)<.2?mid:outer;
    const body=inner.length?inner:inside,fill=dominant(body);
    const rim=dominant(edges),outline=distance(rim,fill)>32&&share(edges,rim)>.55&&distance(rim,outer)>16;
    const ink=[];let top=Infinity,bottom=-1;
    for(let b=0;b<h;b+=step)for(let a=0;a<w;a+=step){
      const p=pixel(a,b);if(distance(p,bg)>54){ink.push(p);top=Math.min(top,b);bottom=Math.max(bottom,b);}
    }
    const fallback=bg[0]+bg[1]+bg[2]<375?'#ffffff':'#17334c';
    return {inkHeight:ink.length?bottom-top+step:0,bg:hex(bg),outer:hex(outer),fill:hex(fill),outline,line:hex(rim),
      strong:share(body,fill)>.45,ink:ink.length?hex(dominant(ink)):fallback,
      complex:share(inside,bg)<.46||!!border.length&&share(border,outer)<.74};
  }
  // White cards can occupy most of a coloured panel. Sample inside each
  // edge, away from the rounded corners, only when the centre is occluded.
  function panelFills(parts){
    if(!state.bound||state.analysisReuse)return;
    const cards=parts.filter(r=>r.kind==='shape'&&['rect','roundRect'].includes(r.preset)&&!r.transparent);
    for(const p of cards){
      const [x,y,w,h]=p.rect;
      if(p.reused||!p.recognized||p.fixedFill||p.paintEdited||p.gradient||p.frame||Math.min(w,h)<48||
        !cards.some(q=>contains(p,q)&&area(q)>=area(p)*.09&&area(q)<area(p)*.86))continue;
      const g=ctx(source),inset=Math.max(3,Math.round(.043*Math.min(w,h)));
      const strips=[g.getImageData(x+inset,y,1,h),g.getImageData(x+w-1-inset,y,1,h),
        g.getImageData(x,y+inset,w,1),g.getImageData(x,y+h-1-inset,w,1)];
      const sides=strips.map(({data})=>{
        const points=[];
        for(let k=0;k<32;k++){
          const pos=4*Math.floor((.18+.64*k/32)*data.length/4);
          if(data[pos+3]>248)points.push(data.subarray(pos,pos+3));
        }
        return points;
      });
      const rgb=dominant(sides.flat());
      if(sides.filter(v=>v.filter(q=>distance(q,rgb)<18).length>=23).length<3)continue;
      const colour=hex(rgb),asRgb=s=>s.slice(1).match(/../g).map(n=>parseInt(n,16));
      if(distance(rgb,asRgb(p.fill))>28&&distance(rgb,asRgb(p.colors.outer))>20)p.fill=colour;
    }
  }
  const isNonRect=k=>!['rect','roundRect'].includes(k);
  function initStyle(r,style=''){
    const c=r.colors,kind=style.match(/^\[shape[: ]+([a-z0-9]+)\]/i)?.[1]?.toLowerCase();
    const type=Object.keys(shapeTypes).find(k=>k.toLowerCase()===kind);
    r.unknownTag=!type&&/^\s*\[shape\s*(?::|\s)[^\]\r\n]*\]/i.test(style);
    if(type&&r.kind!=='erase')r.kind='shape';
    else if(r.unknownTag&&!r.text?.trim()&&r.kind==='text')r.kind='image';
    const fill=style.match(/\bfill\s*=\s*(#[0-9a-f]{6}|none)\b/i)?.[1]?.toLowerCase();
    const line=style.match(/\bline\s*=\s*(#[0-9a-f]{6}|none)\b/i)?.[1]?.toLowerCase();
    const width=Number(style.match(/\bwidth\s*=\s*(\d+(?:\.\d+)?)/i)?.[1]||2);
    r.unknownClear=fill==='none';
    r.unknownInk=style.match(/\b(?:textColor|ink)=(#[a-f0-9]{6})\b/i)?.[1];
    r.declaredFill=fill&&fill!=='none'?fill:null;
    r.fixedFill=/\bfixedFill\b/i.test(style);r.preset=type||'rect';r.fill=r.fixedFill&&fill&&fill!=='none'?fill:c.strong||!fill||fill==='none'?c.fill:fill;
    const end=style.match(/\bfillTo\s*=\s*(#[0-9a-f]{6})\b/i)?.[1]?.toLowerCase();
    const axis=style.match(/\bgradient\s*=\s*([xy])\b/i)?.[1]?.toLowerCase();
    r.gradient=end&&axis&&fill&&fill!=='none'?axis:'';
    r.fillTo=end||(type==='cyclePair'?'#197EB9':'#ffffff');
    if(r.gradient)r.fill=fill;
    r.line=line&&line!=='none'?line:c.outline?c.line:'#315676';
    r.weight=Math.max(.5,Math.min(16,width*scale));
    r.outline=line?line!=='none':c.outline;r.transparent=fill==='none'&&r.outline;
    const dash=style.match(/\bdash\s*=\s*([a-z]+)/i)?.[1]?.toLowerCase();
    r.dash=Object.keys(dashPatterns).find(k=>k.toLowerCase()===dash)||(dash==='dashed'?'dash':dash==='dotted'?'dot':'')||(/二点鎖線/.test(style)?'lgDashDotDot':/一点鎖線/.test(style)?'dashDot':/長破線/.test(style)?'lgDash':/破線/.test(style)?'dash':/点線/.test(style)?'dot':'solid');
    r.layer='auto';r.frame=/\bframe\b/i.test(style);
    if(r.dash!=='solid'&&!line)r.outline=true;
    if(r.frame){r.transparent=true;r.outline=true;}
    if(fill==='none'&&r.outline)r.transparent=true;
    if(r.transparent&&r.dash!=='solid')r.frame=true;
    r.under=null;
    r.flipH=/\bflipH\b(?!\s*=\s*(?:0|false))/i.test(style);
    r.flipV=/\bflipV\b(?!\s*=\s*(?:0|false))/i.test(style);
    if(isBracket(r.preset)){r.transparent=true;r.outline=true;if(!line||line==='none')r.line=fill&&fill!=='none'?fill:c.ink;}
    if(type&&fill&&fill!=='none'&&isNonRect(type))r.fill=fill;
    if(r.preset==='roundRect'){
      const a=style.match(/\b(?:r|radius)\s*=\s*(\d+(?:\.\d+)?)(?:px)?\b/i);
      r.radius=a?Math.min(radiusLimit(r),Number(a[1])):guessRadius(r);
      r.radiusSource=a?'読取指定':r.radius!=null?'画像から推定':'標準';
    }
    return r;
  }
  function underColour(r){return r.under||(r.kind==='text'||r.kind==='erase'?r.colors.bg:r.colors.outer);}
  function shapeControls(r,redraw){
    const toggles=[],wrap=E('div',{className:'lp-actions line'});
    const label=(title,n)=>{n.setAttribute?.('aria-label',r.id+' '+title);wrap.append(E('label',{text:title},[n]));};
    const select=E('select',{title:'形'},Object.entries(shapeTypes).map(([value,text])=>E('option',{value,text})));
    const radius=radiusControls(r,redraw);
    select.value=r.preset;select.addEventListener('change',()=>{
      r.preset=select.value;
      if(r.preset==='cyclePair'&&!r.gradient&&r.fillTo==='#ffffff')r.fillTo=end.value=r.fill;
      if(isBracket(r.preset)){r.transparent=true;r.outline=true;for(const c of toggles)c.n.checked=r[c.key];}
      if(r.preset==='roundRect'&&r.radius==null){r.radius=guessRadius(r);r.radiusSource=r.radius==null?'標準':'画像から推定';}
      radius.sync();syncCycle();redraw();
    });label('形',select);wrap.append(radius.group);
    for(const [key,title,type] of [['fill','塗り','color'],['transparent','塗りなし','checkbox'],['line','線','color'],['outline','枠線','checkbox'],['weight','太さ','number']]){
      const n=E('input',{type,title,...(type==='checkbox'?{checked:r[key]}:{value:r[key]}),...(type==='number'?{min:.5,max:16,step:.5}:{})});
      n.addEventListener('input',()=>{
        r[key]=type==='checkbox'?n.checked:type==='number'?Math.max(.5,Math.min(16,Number(n.value)||.5)):n.value;
        if(key==='fill'){r.transparent=false;r.paintEdited=true;if(!r.gradient)ramp.value='';}
        if(key==='line'||key==='weight')r.outline=true;
        if(r.transparent&&!r.outline){if(key==='transparent')r.outline=true;else r.transparent=false;}
        for(const c of toggles)c.n.checked=r[c.key];
        redraw();
      });
      if(type==='checkbox')toggles.push({n,key});label(title,n);
    }
    const ramp=E('select',{id:'gradient'+r.id},[['auto','設定に従う'],['','単色に固定'],['x','左から右'],['y','上から下']].map(([value,text])=>E('option',{value,text})));
    const end=E('input',{id:'fillTo'+r.id,type:'color',value:r.fillTo||'#ffffff'});
    ramp.value=r.gradient||(r.paintEdited?'':'auto');
    label('グラデーション',ramp);label('終点色',end);
    function syncCycle(){
      if(end.parentElement)end.parentElement.hidden=!r.gradient&&r.preset!=='cyclePair';
      if(end.parentElement?.firstChild?.nodeType===3)end.parentElement.firstChild.nodeValue=r.preset==='cyclePair'&&!r.gradient?'下の矢印':'終点色';
    }
    syncCycle();
    ramp.addEventListener('change',()=>{
      r.paintEdited=ramp.value!=='auto';r.gradient=r.paintEdited?ramp.value:'';
      if(r.gradient&&!isBracket(r.preset)){r.transparent=false;for(const c of toggles)c.n.checked=r[c.key];}
      syncCycle();
      redraw();
    });
    end.addEventListener('input',()=>{r.fillTo=end.value;r.paintEdited=true;redraw();});
    for(const [key,title] of [['flipH','左右反転'],['flipV','上下反転']]){
      const n=E('input',{type:'checkbox',id:key+r.id,checked:!!r[key]});
      n.addEventListener('change',()=>{r[key]=n.checked;redraw();});label(title,n);
    }
    const layer=E('select',{id:'shapeLayer'+r.id},[['auto','自動'],['frame','枠だけを最前面'],['back','表の背面']].map(([value,text])=>E('option',{value,text})));
    layer.value=r.layer||'auto';label('表との重なり',layer);
    layer.addEventListener('change',()=>{
      r.layer=layer.value;
      if(r.layer==='frame')r.outline=true;
      for(const c of toggles)c.n.checked=r[c.key];
      redraw();
    });
    const dash=E('select',{id:'shapeDash'+r.id},Object.keys(dashLabels).map(value=>E('option',{value,text:dashLabels[value]})));
    dash.value=r.dash||'solid';dash.addEventListener('change',()=>{r.dash=dash.value;r.outline=true;for(const c of toggles)c.n.checked=r[c.key];redraw();});label('線種',dash);
    return wrap;
  }
  function patchControls(r,redraw){
    const colour=E('input',{type:'color',title:'背景の補完色',value:underColour(r),'aria-label':r.id+' 補完色'});
    const reset=E('button',{type:'button',text:'自動に戻す'});
    colour.addEventListener('input',()=>{r.under=colour.value;redraw();});
    reset.addEventListener('click',()=>{r.under=null;colour.value=underColour(r);redraw();});
    return {node:E('div',{className:'lp-actions line'},[E('label',{text:'背景の補完色'},[colour]),reset]),sync(){colour.value=underColour(r);}};
  }

  // Compare the outer silhouette, ignoring holes made by letters. Require
  // a close fit and a clear lead over the runner-up to avoid inventing shapes.
  function matchOutline(pixels,count,stride,l,t,w,h){
    const left=new Int32Array(h).fill(w),right=new Int32Array(h).fill(-1);
    for(let i=0;i<count;i++){
      const p=pixels[i],x=p%stride-l,y=Math.floor(p/stride)-t;
      if(x<left[y])left[y]=x;if(x>right[y])right[y]=x;
    }
    const n=48,g=ctx(canvas(n,n));let best=1,second=1,result='';
    for(const preset of ['rect','roundRect','ellipse','diamond','triangle','rtTriangle','pentagon','hexagon','octagon','parallelogram','trapezoid','homePlate','chevron','leftArrow','rightArrow','upArrow','downArrow','leftRightArrow','upDownArrow','plus','flowChartManualInput','flowChartOffpageConnector','flowChartDelay']){
      g.clearRect(0,0,n,n);g.save();g.scale(n/w,n/h);
      drawShape(g,{x:0,y:0,w,h,preset,fill:'#000'});g.restore();
      const data=g.getImageData(0,0,n,n).data;
      let diff=0;
      for(let j=0;j<n;j++){
        const y=Math.floor((j+.5)*h/n);
        for(let i=0;i<n;i++){
          const x=(i+.5)*w/n;
          if((x>=left[y]&&x<right[y]+1)!==(data[4*(n*j+i)+3]>127))diff++;
        }
      }
      const score=diff/(n*n);
      if(score<best){second=best;best=score;result=preset;}else second=Math.min(second,score);
    }
    return best<.05&&second-best>.012?result:'';
  }
  // Only consider components surrounding a known text region.
  // Rectangles require four matching trains of regularly spaced strokes.
  function dashedRects(px,w,h){
    const lum=new Uint8Array(w*h);
    for(let j=0;j<lum.length;j++)lum[j]=(px[4*j]*3+px[4*j+1]*6+px[4*j+2])/10;
    const side=(v)=>{
      const n=v?h:w,m=v?w:h,stride=v?w:1,found=[];
      for(let pos=0;pos<m;pos++){
        const start=v?pos:pos*w,marks=[];let prev=-10;
        for(let x=2;x<n-1;x++){
          const p=start+x*stride,delta=lum[p-2*stride]-lum[p];
          if(delta<15||x-prev<3)continue;
          const a=lum[p],b=lum[p+stride],at=b<a?p+stride:p;
          marks.push([x,at]);prev=x;
        }
        const close=(a,b)=>Math.max(...[0,1,2].map(k=>Math.abs(px[4*a+k]-px[4*b+k])))<=46;
        for(let i=0;i+4<marks.length;){
          let j=i+1,p=marks[j][0]-marks[i][0];
          if(p<4||p>44||!close(marks[i][1],marks[j][1])){i++;continue;}
          while(j+1<marks.length){
            const d=marks[j+1][0]-marks[j][0];
            if(Math.abs(d-p)>Math.max(2,p*.23)||!close(marks[i][1],marks[j+1][1]))break;
            j++;p=(marks[j][0]-marks[i][0])/(j-i);
          }
          if(j-i>=4&&marks[j][0]-marks[i][0]>=29){
            const mid=marks[(i+j)>>1][1];found.push({pos,a:marks[i][0],b:marks[j][0],p,color:[px[4*mid],px[4*mid+1],px[4*mid+2]]});i=j;
          }else i++;
        }
      }
      // Keep the strongest stretches before pair matching to bound work on patterned backgrounds.
      const joined=[];
      for(const s of found){
        const last=joined.at(-1);
        if(last&&last.pos===s.pos&&s.a-last.b<last.p*4.5&&Math.abs(s.p-last.p)<2.2&&last.color.every((v,k)=>Math.abs(v-s.color[k])<=37))last.b=s.b;
        else joined.push(s);
      }
      return joined.sort((a,b)=>(b.b-b.a)-(a.b-a.a)||a.color.reduce((n,v)=>n+v,0)-b.color.reduce((n,v)=>n+v,0)).slice(0,420);
    };
    const H=side(false),V=side(true),rects=[];
    const alike=(a,b)=>Math.abs(a.p-b.p)<Math.max(2.1,a.p*.25)&&a.color.every((v,k)=>Math.abs(v-b.color[k])<53);
    for(const top of H)for(const bot of H){
      if(bot.pos-top.pos<28||!alike(top,bot))continue;
      const pad=Math.min(.085*(top.b-top.a)+5,3*top.p+4);
      if(Math.abs(top.a-bot.a)>pad||Math.abs(top.b-bot.b)>pad)continue;
      const intact=v=>Math.abs(v.a-top.pos)<pad&&Math.abs(v.b-bot.pos)<pad;
      const matches=V.filter(v=>alike(top,v)&&v.a>=top.pos-pad&&v.b<=bot.pos+pad&&(intact(v)||v.b-v.a>=(bot.pos-top.pos)*.69));
      const left=matches.find(v=>Math.abs(v.pos-top.a)<pad&&Math.abs(v.pos-bot.a)<pad);
      const right=matches.find(v=>Math.abs(v.pos-top.b)<pad&&Math.abs(v.pos-bot.b)<pad);
      if(!left||!right||!(intact(left)||intact(right))||right.pos-left.pos<28)continue;
      const rect=[left.pos,top.pos,right.pos-left.pos,bot.pos-top.pos];
      if(rects.some(o=>o.rect.every((n,k)=>Math.abs(n-rect[k])<=5)))continue;
      const thick=Math.min(8,Math.max(1,H.filter(v=>Math.abs(v.pos-top.pos)<=3&&Math.abs(v.a-top.a)<pad&&Math.abs(v.b-top.b)<pad&&alike(v,top)).length));
      rects.push({rect,color:top.color,weight:thick,dash:top.p<thick*4?'dot':'dash'});
      if(rects.length>=24)return rects;
    }
    return rects;
  }
  function detectDashedFrames(){
    if(!source)return 0;
    const k=Math.min(1,1600/Math.max(source.width,source.height)),w=Math.max(1,Math.round(source.width*k)),h=Math.max(1,Math.round(source.height*k));
    const c=canvas(w,h),g=ctx(c);g.drawImage(source,0,0,w,h);
    let next=1,count=0;
    for(const entry of dashedRects(g.getImageData(0,0,w,h).data,w,h)){
      if(items.length>=300)break;
      const rect=entry.rect.map((v,i)=>Math.round(v*(i%2?source.height/h:source.width/w)));
      const same=r=>r.kind==='shape'&&r.rect.every((v,i)=>Math.abs(v-rect[i])<=Math.min(6/k,Math.max(2,rect[i%2+2]*.06)));
      if(items.some(r=>same(r)&&isFrame(r)))continue;
      const colors=sample(ctx(source),rect),line=hex(entry.color);
      while(items.some(q=>q.id==='F'+next))next++;
      const r=initStyle({id:'F'+next++,rect,kind:'shape',colors,text:'',ink:colors.ink,bold:false,align:'left',size:null},
        '[shape:rect] frame fill=none line='+line+' width='+Math.min(16,entry.weight/k)+' dash='+entry.dash);
      items.push(r);count++;
    }
    return count;
  }

  function detectCards(){
    if(!source||busy)return 0;
    const k=Math.min(1,1500/Math.max(source.width,source.height));
    const w=Math.round(source.width*k),h=Math.round(source.height*k);
    if(w<10||h<10)return 0;
    const c=canvas(w,h),g=ctx(c);g.drawImage(source,0,0,w,h);
    const d=g.getImageData(0,0,w,h).data,mask=new Uint8Array(w*h),todo=new Int32Array(w*h);
    const rim=[];
    for(let x=0;x<w;x++)for(const y of [0,h-1])rim.push(d.subarray(4*(y*w+x),4*(y*w+x)+3));
    for(let y=0;y<h;y++)for(const x of [0,w-1])rim.push(d.subarray(4*(y*w+x),4*(y*w+x)+3));
    const bg=dominant(rim);
    for(let i=0;i<w*h;i++){
      const j=4*i;mask[i]=((d[j]-bg[0])**2+(d[j+1]-bg[1])**2+(d[j+2]-bg[2])**2)>22**2?1:0;
    }
    const words=items.filter(r=>r.kind==='text'&&!r.mergedBy);
    let count=0,next=1;
    for(let i=0;i<mask.length&&items.length<300&&count<60;i++){
      if(mask[i]!==1)continue;
      let l=w,t=h,r=0,b=0,end=0,head=0;
      const add=j=>{if(mask[j]===1){mask[j]=2;todo[end++]=j;}};
      add(i);
      while(head<end){
        const j=todo[head++],x=j%w,y=(j-x)/w;
        l=Math.min(l,x);t=Math.min(t,y);r=Math.max(r,x);b=Math.max(b,y);
        if(x)add(j-1);if(x<w-1)add(j+1);if(y)add(j-w);if(y<h-1)add(j+w);
      }
      const dx=r-l+1,dy=b-t+1;
      if(dx<24||dy<14||dx*dy>w*h*.9||end<(dx+dy)*1.45)continue;
      const rect=[Math.round(l*source.width/w),Math.round(t*source.height/h)];
      rect.push(Math.round((r+1)*source.width/w)-rect[0],Math.round((b+1)*source.height/h)-rect[1]);
      const obj={kind:'shape',rect};
      if(!words.some(q=>contains(obj,q)&&area(q)<area(obj)*.92))continue;
      if(items.some(q=>q.kind==='shape'&&q.rect.every((n,j)=>Math.abs(n-rect[j])<Math.max(6,rect[j%2+2]*.08))))continue;
      let sides=0;
      for(let m=0;m<25;m++){
        const u=l+Math.floor(dx*(.2+.6*m/25)),v=t+Math.floor(dy*(.2+.6*m/25));
        for(const j of [t*w+u,b*w+u,v*w+l,v*w+r])if(mask[j])sides++;
      }
      const rounded=[t*w+l,t*w+r,b*w+l,b*w+r].every(j=>!mask[j]);
      const preset=sides>=92||rounded&&dx>dy*1.6&&guessRadius(obj)!=null?(rounded?'roundRect':'rect'):matchOutline(todo,end,w,l,t,dx,dy);
      if(!preset)continue;
      const colors=sample(ctx(source),rect);
      if(sides<92&&end>dx*dy*.32){
        const body=[];
        for(let a=0;a<end;a+=Math.ceil(end/1000)){const j=todo[a]*4;body.push(d.subarray(j,j+3));}
        const fill=dominant(body);
        if(body.filter(v=>distance(v,fill)<24).length<body.length*.72)continue;
        colors.strong=true;colors.fill=hex(fill);
      }
      if(!colors.strong||colors.outer===colors.fill&&!colors.outline)continue;
      while(items.some(q=>q.id==='C'+next))next++;
      items.push(initStyle({...obj,id:'C'+next++,colors,text:'',ink:colors.ink,bold:false,align:'left',size:null},'[shape:'+preset+']'));count++;
    }
    return count;
  }

  // Ratios are always relative to the original box. Neither the OCR data
  // nor the top-left corner changes, even after clipping and resetting.
  function resizeBox(r,wx,hy){
    const [x,y,w,h]=r.initialRect||(r.initialRect=r.rect.slice());
    r.sx=wx;r.sy=hy;
    const width=Math.max(1,Math.round(w*wx/100)),high=Math.max(1,Math.round(h*hy/100));
    r.rect=[x,y,Math.min(source.width-x,width),Math.min(source.height-y,high)];
    r.clipped=r.rect[2]<width||r.rect[3]<high;r.syncEdges?.();
  }
  function sizePanel(redraw){
    const button=(id,text,fn)=>{
      const b=E('button',{type:'button',id,text});b.addEventListener('click',()=>{if(!busy)fn();});return b;
    };
    const line=(...children)=>E('div',{className:'sizeLine'},children);
    const summary=E('summary',{text:'範囲補正　左上を固定'});
    const group=E('select',{id:'sizeGroup','aria-label':'補正の対象'});
    const manual=E('input',{id:'sizeManual',type:'checkbox',checked:false});
    const link=E('input',{id:'sizeLink',type:'checkbox',checked:true});
    const note=E('small',{id:'sizeNote',role:'status'});
    const overlay=button('sizeOverlay','元画像に重ねる',()=>{
      sourceToggle.value=sourceToggle.value==='3'?'0':'3';redraw();
    });
    const range=(id,text)=>{
      const slider=E('input',{type:'range',id,min:50,max:180,step:1,value:'100','aria-label':text+'の倍率（%）'});
      const output=E('strong',{text:'100%'});
      slider.addEventListener('input',()=>apply(Number(slider.value),id,false));
      slider.addEventListener('change',()=>{if(!busy){showRows();redraw();}});
      return {slider,output,el:E('label',{className:'sizeAxis',text},[slider,output])};
    };
    const x=range('sizeWidth','幅'),y=range('sizeHeight','高さ');
    const presets=[112,116,120,125,133,143].map(n=>button('size'+n,n+'%',()=>apply(n,'both',true)));
    const reset=button('sizeReset','100%に戻す',()=>apply(100,'both',true));
    const panel=E('details',{id:'sizePanel',hidden:true},[summary,
      line(group,E('label',{text:'手動・検出分も含む'},[manual]),overlay),
      line(...presets,reset),
      E('div',{className:'sizeGrid'},[x.el,y.el,E('label',{text:'連動'},[link])]),
      note,E('style',{text:`
      #sizePanel{margin:8px 0;padding:7px 11px;border:1px solid #c6dcd9;background:#f4f9f8;border-radius:9px;color:#163d43;font-size:13px}
      #sizePanel summary{font-weight:650;cursor:pointer;color:#126155}
      #sizePanel .sizeLine,#sizePanel .sizeGrid,#sizePanel label{display:flex;align-items:center;gap:6px;flex-wrap:wrap;margin:6px 0}
      #sizePanel label{font-size:12px;margin:0;white-space:nowrap;flex-wrap:nowrap}
      #sizePanel button,#sizePanel select{font-size:12px;padding:4px 8px;width:auto;max-width:100%}
      #sizePanel select{max-width:min(100%,225px)}
      #sizePanel input{accent-color:#097968;width:auto;margin:0;min-height:0}
      #sizePanel label.sizeAxis{flex:1 1 155px;min-width:0}
      #sizePanel input[type=range]{flex:1;min-width:55px;width:90px;cursor:pointer;padding:0;height:22px}
      #sizePanel strong{min-width:39px;font-variant-numeric:tabular-nums;text-align:right}
      #sizePanel small{display:block;font-weight:400;color:#425e69;font-size:12px}
      #sizePanel button:hover{background:#d7ece8}
      `})]);
    const all=()=>items.filter(r=>!r.mergedBy&&['text','shape','image'].includes(r.kind));
    const targets=()=>all().filter(r=>group.value.startsWith('@')?group.value==='@'+r.id:
      (manual.checked||r.recognized)&&(group.value==='all'||r.kind===group.value));
    const label={shape:'図形',text:'文字枠',image:'図版',all:'すべて'};
    function sync(){
      const set=targets(),single=group.value.startsWith('@');
      const limited=set.filter(r=>r.clipped).length;
      manual.disabled=busy||single;
      const modified=all().filter(r=>(r.sx||100)!==100||(r.sy||100)!==100).length;
      summary.textContent='範囲補正　左上を固定'+(modified?'　補正済み '+modified+'件':'');
      for(const [k,c] of [['sx',x],['sy',y]]){
        const n=set[0]?.[k]||100;
        c.slider.value=String(n);c.output.textContent=set.some(r=>(r[k]||100)!==n)?'混在':n+'%';
      }
      for(const b of [x.slider,y.slider,link,...presets,reset])b.disabled=busy||!set.length;
      note.textContent=(set.length?(single?set[0].id+'　'+set[0].rect.slice(2).join(' × ')+' px':'対象 '+set.length+'件')+'　'+(limited?limited+'件は画像端で制限。':'')+' 面積が約75%なら縦横116%が目安です。':'対象なし。種類を変更するか、手動・検出分も含めてください。')+(sourceToggle.value==='3'?'　破線は補正前、緑は現在の枠です。':'');
      overlay.textContent=sourceToggle.value==='3'?'仕上がりに戻る':'元画像に重ねる';
    }
    function apply(n,axis,commit){
      if(busy||!Number.isFinite(n)||n<50||n>180)return;
      for(const r of targets())resizeBox(r,link.checked||axis!=='sizeHeight'?n:r.sx||100,link.checked||axis!=='sizeWidth'?n:r.sy||100);
      if(commit)showRows();
      redraw();
    }
    function rebuildList(reset=false){
      const a=all();panel.hidden=!a.length;
      if(reset){manual.checked=!a.some(r=>r.recognized);link.checked=true;panel.open=false;}
      const old=reset?'':group.value;
      const entries=Object.entries(label).map(([value,text])=>E('option',{value,text:text+(value==='all'?'':'のみ')}));
      for(const r of a)entries.push(E('option',{value:'@'+r.id,text:'個別　'+r.id+' '+(r.text||label[r.kind]).slice(0,14)}));
      group.replaceChildren(...entries);
      const available=a.filter(r=>manual.checked||r.recognized);
      group.value=entries.some(n=>n.value===old)?old:available.some(r=>r.kind==='shape')?'shape':available[0]?.kind||'shape';
      sync();
    }
    function focus(r){
      group.value='@'+r.id;panel.open=true;sourceToggle.value='3';redraw();
      panel.scrollIntoView?.({block:'nearest'});
    }
    function draw(g){
      sync();
      if(sourceToggle.value!=='3')return;
      g.save();
      for(const r of targets()){
        const old=coords({rect:r.initialRect||r.rect}),now=coords(r);
        if(old.w!==now.w||old.h!==now.h){
          g.setLineDash([5,4]);g.strokeStyle='#ff862c';g.lineWidth=2;g.strokeRect(old.x,old.y,old.w,old.h);
        }
        g.setLineDash([]);g.strokeStyle='#ffffff';g.lineWidth=3;g.strokeRect(now.x,now.y,now.w,now.h);
        g.strokeStyle='#008b67';g.lineWidth=1.7;g.strokeRect(now.x,now.y,now.w,now.h);g.fillStyle='#008b67';g.fillRect(now.x,now.y,5,5);
      }
      g.restore();
    }
    group.addEventListener('change',redraw);manual.addEventListener('change',redraw);
    return {panel,rebuildList,focus,draw,sync};
  }


  // Visible positions stay in slide units. Compute crop offsets in original
  // pixels, after clipping each outer edge independently to the bitmap.
  // Adjust the visible source window only. The separate crop margin determines
  // how much of the surrounding material is retained in the PowerPoint file.
  function cropEdges(r,redraw){
    const node=E('details',{id:'edges'+r.id},[E('summary',{text:'切り抜きの四辺を調整'})]);
    const reset=E('button',{type:'button',text:'元の範囲に戻す',id:'resetCrop'+r.id});
    const fields=[],line=E('div',{className:'lp-actions line'});
    const sync=()=>{
      const [x,y,w,h]=r.rect;
      [x,y,x+w,y+h].forEach((v,i)=>{fields[i].value=String(v);});
    };
    function change(rect){
      if(busy)return;
      r.cropStart??=r.initialRect?.slice()||r.rect.slice();
      r.rect=rect;r.initialRect=rect.slice();r.sx=r.sy=100;r.clipped=false;
      sourceToggle.value='4';sync();redraw();
    }
    ['左','上','右','下'].forEach((title,i)=>{
      const edge=E('input',{type:'number',min:0,max:i%2?source.height:source.width,step:1,
        id:'cropEdge'+i+r.id,'aria-label':r.id+' 切り抜き '+title,style:'width:74px'});
      fields.push(edge);line.append(E('label',{text:title},[edge]));
      edge.addEventListener('change',()=>{
        if(!String(edge.value).trim()||!Number.isFinite(+edge.value)||busy){sync();return;}
        const [x,y,w,h]=r.rect,b=[x,y,x+w,y+h],n=Math.round(+edge.value);
        b[i]=i<2?Math.max(0,Math.min(n,b[i+2]-1)):Math.min(i===2?source.width:source.height,Math.max(n,b[i-2]+1));
        change([b[0],b[1],b[2]-b[0],b[3]-b[1]]);
      });
    });
    const preview=E('button',{type:'button',text:'仕上がりを見る'});
    preview.addEventListener('click',()=>{if(!busy){sourceToggle.value='0';redraw();}});
    reset.addEventListener('click',()=>change((r.cropStart||r.initialRect||r.rect).slice()));
    const correct=E('input',{type:'checkbox',checked:!r.keepPixels,id:'cleanCrop'+r.id});
    correct.addEventListener('change',()=>{if(!busy){r.keepPixels=!correct.checked;sourceToggle.value='0';redraw();}});
    node.append(E('small',{text:'元画像の左上からの座標（px）。右と下は枠の終点です。'}),line,
      E('div',{className:'lp-actions line'},[reset,preview]),
      E('label',{},[correct,E('span',{text:'この図版にも二重写り補正を適用'})]));
    // Let the user opt in to a two-arrow replacement. A centred label is
    // enough to offer the control, never enough to change the picture.
    const [x,y,w,h]=r.rect;
    if(w>=48&&w/h>.65&&w/h<1.55&&items.some(t=>{
      if(t.kind!=='text'||!t.text.trim()||grid.owns(t)||!contains(r,t))return false;
      const [a,b,u,v]=t.rect;
      return Math.abs(a+u/2-x-w/2)<.2*w&&Math.abs(b+v/2-y-h/2)<.3*h;
    })){
      const cycle=E('button',{id:'toCycle'+r.id,type:'button',text:'図版を上下2本の循環矢印に置換'});
      cycle.addEventListener('click',()=>{
        if(busy)return;
        r.kind='shape';r.preset='cyclePair';r.gradient='x';r.fill='#d84172';r.fillTo='#0875bb';
        r.transparent=r.outline=r.flipH=r.flipV=false;r.layer='auto';r.paintEdited=true;
        sourceToggle.value='0';showRows();redraw();
      });
      node.append(cycle,E('small',{text:'図版全体を置き換えます。別の文字枠は維持します。種類を図版に戻すと取り消せます。'}));
    }
    r.syncEdges=sync;sync();return node;
  }

  // Test source pixels of an existing text box. Never match by words.
  const inkCache=new WeakMap();
  function flatCaption(t){
    const [x,y,w,h]=t.rect;
    if(w<5||h<5||w*h>250000||x<2||y<2||x+w+2>source.width||y+h+2>source.height)return null;
    const key=t.rect.join(',')+'|'+t.initialInk;
    const cached=inkCache.get(t);
    if(cached?.key===key&&cached.source===source)return cached.patch;
    const inspect=()=>{
      const ink=t.initialInk?.match(/[a-fA-F0-9]{2}/g)?.map(c=>parseInt(c,16));
      if(ink?.length!==3)return null;
      const W=w+4,H=h+4;
      const data=ctx(source).getImageData(x-2,y-2,W,H).data;
      const pixel=i=>[data[i*4],data[i*4+1],data[i*4+2]];
      const rim=[];
      for(let i=0;i<W;i++)rim.push(pixel(i),pixel((H-1)*W+i));
      for(let j=1;j<H-1;j++)rim.push(pixel(j*W),pixel((j+1)*W-1));
      const bg=dominant(rim),contrast=distance(bg,ink);
      if(contrast<92||rim.some(v=>distance(v,bg)>88)||rim.filter(v=>distance(v,bg)>48).length>Math.min(2,rim.length*.01)||
        rim.filter(v=>distance(v,bg)>23).length>rim.length*.035)return null;
      let solid=0,foreign=0,marks=0;
      const d=ink.map((c,i)=>c-bg[i]);
      for(let i=0;i<W*H;i++){
        if(data[i*4+3]<250)return null;
        const p=pixel(i);
        if(distance(p,bg)<27)continue;
        marks++;
        const a=((p[0]-bg[0])*d[0]+(p[1]-bg[1])*d[1]+(p[2]-bg[2])*d[2])/(contrast*contrast);
        if(a>.65)solid++;
        if(a<0||a>1.35||distance(p,bg.map((v,k)=>v+d[k]*a))>54)foreign++;
      }
      if(solid<Math.max(5,w*h*.018)||marks>w*h*.66||foreign>marks*.08)return null;
      return {rect:[x-1,y-1,w+2,h+2],fill:hex(bg)};
    };
    const patch=inspect();inkCache.set(t,{key,source,patch});return patch;
  }
  // A corner of an imprecise picture may enter a line of text. Locate
  // each axis independently from the two strips outside the picture.
  const cornerCache=new WeakMap();
  function captionCorner(t,objects,em){
    if(outputFormat.value!=='pptx'||!cropping.correct.checked||!rebuild()||!state.bound||state.analysisReuse||
      !t.recognized||t.replaced||t.readText!==t.text||t.vertical||t.size!=null||t.uncertain||t.ink!==t.initialInk||
      t.spans?.length||t.markers?.length||/[\r\n□]/.test(t.text)||!/^#[\da-f]{6}$/i.test(t.ink)||
      (t.sx||100)!==100||(t.sy||100)!==100||em<4)return;
    const [x,y,w,h]=t.rect;
    if(h<12||w<4*h||w*h>60000||x<2||y<2||x+w+2>source.width||y+h+2>source.height)return;
    let pic;
    for(const q of objects){
      if(q===t||q.kind==='shape'&&contains(q,t))continue;
      const [a,b,c,d]=q.rect;
      if(a>=x+w+2||a+c<=x-2||b>=y+h+2||b+d<=y-2)continue;
      if(pic||q.kind!=='image'||q.keepPixels)return;
      pic=q;
    }
    if(!pic)return;
    const [l,u,pw,ph]=pic.rect;
    const east=l>x,south=u>y;
    const ix=east?l-x:l+pw-x,iy=south?u-y:u+ph-y;
    if(ix<=0||ix>=w||iy<=0||iy>=h||(east?l+pw<x+w:l>x)||(south?u+ph<y+h:u>y)||
      (east?ix:w-ix)<.58*w||(south?iy:h-iy)<.36*h||pw<h||ph<h)return;
    const key=[...t.rect,...pic.rect,t.ink,em].join(',');
    const old=cornerCache.get(t);
    if(old&&old.source===source&&old.pic===pic&&old.key===key)return old.value;
    const entry={source,pic,key};cornerCache.set(t,entry);
    const rgb=t.ink.slice(1).match(/../g).map(c=>parseInt(c,16));
    const data=ctx(source).getImageData(x,y,w,h).data;
    let a=w,b=h,c=0,d=0;
    for(let j=0;j<h;j++)for(let i=0;i<w;i++){
      const k=4*(j*w+i);
      if(data[k+3]<250)return;
      if(Math.hypot(data[k]-rgb[0],data[k+1]-rgb[1],data[k+2]-rgb[2])>80)continue;
      if(south?j<iy:j>=iy){a=Math.min(a,i);c=Math.max(c,i+1);}
      if(east?i<ix:i>=ix){b=Math.min(b,j);d=Math.max(d,j+1);}
    }
    // Keep the opposite edges of the AI box. The two newly measured
    // edges must enclose a plausible line and have a clean outside rim.
    if(c-a<w*.78||d-b<h*.53||!(a<ix&&ix<c&&b<iy&&iy<d))return;
    const font=(c-a)/em;
    if(font<(d-b)*.83||font>(d-b)*1.26)return;
    const x0=east?0:a,y0=south?0:b,x1=east?c:w,y1=south?d:h;
    // The final glyph may extend a pixel beyond the sampled strips.
    let flat;
    for(const [dx,dy] of [[0,0],[0,1],[1,0],[1,1]]){
      if(x1-x0+dx>w||y1-y0+dy>h)continue;
      flat=flatCaption({...t,rect:[x+x0-(east?0:dx),y+y0-(south?0:dy),x1-x0+dx,y1-y0+dy]});
      if(flat)break;
    }
    if(!flat)return;
    const [px,py,fw,fh]=flat.rect;
    const L=Math.max(px,l),T=Math.max(py,u),R=Math.min(px+fw,l+pw),B=Math.min(py+fh,u+ph);
    if(R-L<2||B-T<2)return;
    return entry.value={rect:t.rect,estimate:font,corner:{pic,t,edge:true,cut:true,rect:[L,T,R-L,B-T]}};
  }
  let patches=[];
  // An illustration can have its own thin mount inside a larger panel.
  // Ignore close-fitting mounts only for the comparison, never in the PPTX.
  let frontBubbles=new Set(),overlayCuts=[];
  function samePanel(pool,pic,parent){
    let frame=enclosing(pool,pic);
    while(frame&&frame!==parent&&['rect','roundRect'].includes(frame.preset)&&
          frame.rect[2]<=pic.rect[2]*1.16&&frame.rect[3]<=pic.rect[3]*1.16){
      frame=enclosing(pool,frame);
    }
    return frame===parent;
  }
  const rgbParts=s=>s.slice(1).match(/../g).map(c=>parseInt(c,16));
  function overlayMask(r,pic,labels,props){
    // Only knock out high-confidence, outlined overlays in a single picture.
    // The lost area remains transparent. Do not synthesise hidden content.
    if(!r.outline||r.dash!=='solid'||!r.line||r.gradient||r.flipH||r.flipV||
       !['rect','roundRect','wedgeRoundRectCallout'].includes(r.preset))return;
    const fill=rgbParts(r.fill),line=rgbParts(r.line);
    if(distance(fill,line)<75)return;
    const [x,y,w,h]=r.rect,[a,b,c,d]=pic.rect;
    const pen=r.weight/scale,pad=Math.min(6,Math.ceil(pen/2)+1);
    const l=Math.max(x-pad,a),u=Math.max(y-pad,b);
    const W=Math.min(x+w+pad,a+c)-l,H=Math.min(y+h+pad,b+d)-u;
    if(W<10||H<10||W*H>100000)return;
    const tile=canvas(W,H),g=ctx(tile);
    drawShape(g,{...props,x:x-l,y:y-u,w,h,fill:'#ffffff',line:'#ffffff',weight:pen});
    const pixels=ctx(source).getImageData(l,u,W,H).data;
    const mask=g.getImageData(0,0,W,H),m=mask.data;
    const near=(i,v,t)=>Math.abs(pixels[i]-v[0])<=t&&Math.abs(pixels[i+1]-v[1])<=t&&Math.abs(pixels[i+2]-v[2])<=t;
    // Anti-aliased glyph edges blend the original ink and background.
    const blend=(i,v)=>{
      const d0=v[0]-fill[0],d1=v[1]-fill[1],d2=v[2]-fill[2];
      const a=pixels[i]-fill[0],b=pixels[i+1]-fill[1],c=pixels[i+2]-fill[2];
      const t=(a*d0+b*d1+c*d2)/(d0*d0+d1*d1+d2*d2||1);
      return t>=0&&t<=1&&Math.hypot(a-t*d0,b-t*d1,c-t*d2)<28;
    };
    const runs=labels.map(t=>({ink:rgbParts(t.initialInk),box:t.rect}));
    let solid=0,matched=0,outline=0,seen=0;
    const tail=r.preset==='wedgeRoundRectCallout';
    for(let j=0;j<H;j++)for(let k=0;k<W;k++){
      const i=4*(j*W+k),dx=l+k-x,dy=u+j-y;
      const core=m[i+3]>127;
      // The pointer in an original balloon can sit to either side of
      // PowerPoint's preset pointer. Only remove matching paint near it.
      const tip=tail&&dy>=h/1.125-pen&&dx>0&&dx<w;
      const edge=near(i,line,48),body=near(i,fill,38);
      if(core){
        seen++;
        if(body)solid++;
        if(edge)outline++;
      }
      const ink=core&&!body&&!edge&&runs.some(({ink,box:[X,Y,A,B]})=>
        l+k>=X-2&&l+k<X+A+2&&u+j>=Y-2&&u+j<Y+B+2&&(near(i,ink,50)||blend(i,ink)));
      if(core&&(body||edge||ink))matched++;
      m[i+3]=pixels[i+3]>245&&((core&&(body||edge||ink))||(tip&&(edge||body))||
        (edge&&Math.min(Math.abs(dx),Math.abs(dy),Math.abs(dx-w),Math.abs(dy-h))<=pad))?255:0;
    }
    if(seen<100||solid<seen*.55||matched<seen*.83||outline<Math.max(6,Math.min(W,H)*.5))return;
    // Include antialiased gaps between adjacent verified pixels.
    const old=m.slice();
    for(let j=1;j<H-1;j++)for(let k=1;k<W-1;k++){
      const i=4*(j*W+k)+3;
      if((old[i-4]&&old[i+4])||(old[i-4*W]&&old[i+4*W]))m[i]=255;
    }
    g.putImageData(mask,0,0);
    return {pic,tile,l,u};
  }
  function findBubbles(pics,texts){
    frontBubbles=new Set();overlayCuts=[];
    if(outputFormat.value!=='pptx'||!cropping.correct.checked||!rebuild()||state.analysisReuse||!state.bound||!pics.length)return;
    const pool=items.filter(q=>!grid.owns(q));
    for(const r of shapeList()){
      if(pics.some(q=>q.sourceHint==='picture'&&q.frontNotes.includes(r.id))&&r.layer==='auto'&&!r.transparent&&!isFrame(r)){
        frontBubbles.add(r);continue;
      }
      const note=['rect','roundRect'].includes(r.preset);
      if(!r.recognized||r.transparent||r.layer!=='auto'||isFrame(r)||r.paintEdited||r.gradient||grid.barShapes.has(r)||
         (!note&&!['wedgeRoundRectCallout','wedgeRectCallout','wedgeEllipseCallout','cloud','cloudCallout'].includes(r.preset))||
         !/^#[a-f\d]{6}$/i.test(r.fill))continue;
      const [x,y,w,h]=r.rect,labels=texts.filter(t=>t.recognized&&!t.uncertain&&t.text.trim()&&contains(r,t)&&enclosing(pool,t)===r);
      if(!labels.length)continue;
      const parent=enclosing(pool,r),rgb=rgbParts(r.fill);
      let verified=null,unsafe=false;
      for(const pic of pics){
        const [l,u,p,q]=pic.rect,L=Math.max(l,x),T=Math.max(y,u);
        const W=Math.min(x+w,l+p)-L,H=Math.min(y+h,u+q)-T;
        if(W<=0||H<=0)continue;
        if(verified||pic.kind!=='image'||pic.keepPixels||!samePanel(pool,pic,parent)||
           W*H>p*q*.21||W*H>w*h*.52||W*H>90000){unsafe=true;break;}
        if(W<4||H<4||W*H<w*h*(r.preset.startsWith('cloud') ? .10 : .05))continue;
        const data=ctx(source).getImageData(L,T,W,H).data;
        let count=0;
        for(let k=0;k<data.length;k+=4)if(data[k+3]>245&&
          Math.hypot(data[k]-rgb[0],data[k+1]-rgb[1],data[k+2]-rgb[2])<36)count++;
        if(count<W*H*(note ? .60 : .45)){unsafe=true;break;}
        verified=pic;
      }
      if(!verified||unsafe)continue;
      const props=shapeData(r);
      if(props.gradient)continue;
      const cut=overlayMask(r,verified,labels,props);
      // With no outline, a light rectangle may simply be the page
      // background. Never promote an ambiguous panel over an image.
      if(note&&!cut)continue;
      frontBubbles.add(r);
      if(cut&&!pics.some(p=>{
        if(p===verified)return false;
        const [a,b,w,h]=p.rect;
        return a<cut.l+cut.tile.width&&b<cut.u+cut.tile.height&&a+w>cut.l&&b+h>cut.u;
      }))overlayCuts.push(cut);
    }
  }
  function removeOverlayPixels(g,x,y,which){
    g.save();g.globalCompositeOperation='destination-out';
    for(const cut of overlayCuts)if(!which||cut.pic===which)g.drawImage(cut.tile,cut.l-x,cut.u-y);
    g.restore();
  }
    // Work in source pixels, never compare the wording of two captions.
  // The computed rectangle is transient. Manual crop coordinates stay intact.
  const captionControls=new WeakMap(),captionPixels=new WeakMap(),trimCache=new WeakMap();
  const autoTrims=new Map(),captionBackings=new Map();
  function captionFill(r){return r.boxFill===undefined?captionBackings.get(r):r.boxFill;}
  function visiblePhoto(r){return autoTrims.get(r)||r.rect;}
  function intersection(a,b){
    const x=Math.max(a[0],b[0]),y=Math.max(a[1],b[1]);
    const w=Math.min(a[0]+a[2],b[0]+b[2])-x,h=Math.min(a[1]+a[3],b[1]+b[3])-y;
    return w>0&&h>0?[x,y,w,h]:null;
  }
  // Fit an affine background from the rim, rejecting isolated strokes and
  // JPEG noise. Require support on both axes and inside the bounding box.
  function captionPlane(data,W,H,inset){
    let points=[];
    for(let j=inset;j<H-inset;j++)for(let i=inset;i<W-inset;i++){
      if(i>=inset+2&&i<W-inset-2&&j>=inset+2&&j<H-inset-2){i=W-inset-3;continue;}
      const k=4*(j*W+i);
      if(data[k+3]>=250)points.push([i/W,j/H,data[k],data[k+1],data[k+2]]);
    }
    const total=points.length;
    if(total<3*(W+H-4*inset))return;
    for(let pass=0;pass<4;pass++){
      let x=0,y=0,xx=0,yy=0,xy=0;
      for(const p of points){x+=p[0];y+=p[1];}
      x/=points.length;y/=points.length;
      for(const p of points){xx+=(p[0]-x)**2;yy+=(p[1]-y)**2;xy+=(p[0]-x)*(p[1]-y);}
      const det=xx*yy-xy*xy;
      if(det<.002*points.length**2)return;
      const coeff=[2,3,4].map(k=>{
        let a=0,b=0,c=0;
        for(const p of points){a+=(p[0]-x)*p[k];b+=(p[1]-y)*p[k];c+=p[k];}
        const dx=(a*yy-b*xy)/det,dy=(b*xx-a*xy)/det;
        return [dx,dy,c/points.length-x*dx-y*dy];
      });
      const color=(i,j)=>coeff.map(([dx,dy,c])=>Math.min(255,Math.max(0,dx*i+dy*j+c)));
      const errors=points.map(p=>distance(color(p[0],p[1]),p.slice(2)));
      if(pass===3){
        if(errors.filter(e=>e<=17).length<total*.69||coeff.some(([a,b])=>Math.abs(a)+Math.abs(b)>132))return;
        return (i,j)=>color(i/W,j/H);
      }
      const limit=Math.max(18,2.4*errors.slice().sort((a,b)=>a-b)[errors.length>>1]);
      points=points.filter((p,i)=>errors[i]<limit);
      if(points.length<.7*total)return;
    }
  }
  function inspectCaption(t){
    const [x,y,w,h]=t.rect;
    if(Math.min(w,h)<6||w*h>160000||t.markers?.length||t.instruction)return;
    const colors=[...new Set([t.initialInk,...(t.sourceInks||[])])];
    if(colors.length>4||colors.some(c=>!/^#[0-9a-f]{6}$/i.test(c)))return;
    const line=(t.vertical?w:h)/t.readText.split(/\r?\n/).length;
    const pad=Math.min(9,Math.max(3,Math.round(line*.21)));
    const rect=intersection([x-pad,y-pad,w+2*pad,h+2*pad],[0,0,source.width,source.height]);
    if(!rect)return;
    const [L,T,W,H]=rect,key=[...rect,...t.rect,...colors,t.vertical,t.readText].join('|');
    const old=captionPixels.get(t);
    if(old?.source===source&&old.key===key)return old.result;
    const cache={source,key};captionPixels.set(t,cache);
    const data=ctx(source).getImageData(...rect).data;
    let bg;
    // A nearby border may contaminate one rim. Retry closer to the text
    // but keep the same analysis window for glyphs extending outside it.
    for(let offset=0;offset<=pad-2&&!bg;offset+=2)bg=captionPlane(data,W,H,offset);
    if(!bg)return;
    const inks=colors.map(rgbParts),n=W*H,signal=new Uint8Array(n);
    let foreign=0,core=0,marked=0,flat=0;
    for(let pos=0;pos<n;pos++){
      const i=pos%W,j=(pos/W)|0,k=pos*4;
      const inside=L+i>=x&&L+i<x+w&&T+j>=y&&T+j<y+h;
      if(data[k+3]<250){if(inside)return;continue;}
      const base=bg(i,j),r=data[k]-base[0],g=data[k+1]-base[1],b=data[k+2]-base[2];
      const delta=r*r+g*g+b*b;
      if(delta<16*16){if(inside)flat++;continue;}
      for(const ink of inks){
        const u=ink[0]-base[0],v=ink[1]-base[1],z=ink[2]-base[2],d=u*u+v*v+z*z;
        if(d<78*78)continue;
        const a=(r*u+g*v+b*z)/d;
        if(a<.05||a>1.4||delta-a*a*d>Math.min(60*60,19*19+delta*.075))continue;
        const solid=a>=.50&&delta>54*54;
        signal[pos]=Math.max(signal[pos],solid?2:1);
      }
      if(!inside)continue;
      if(signal[pos]===2)core++;
      if(signal[pos])marked++;
      else if(delta>32*32)foreign++;
    }
    if(core<Math.max(7,w*h*.017)||marked>w*h*.58||flat<w*h*.43||
       foreign>Math.min(.055*w*h,.22*marked))return;
    // Continuous rules, outlines and material exiting the patch are not
    // evidence of text. Do not bridge across them or paint their bounding box.
    const todo=new Int32Array(n),mask=new Uint8Array(n);
    let used=0,left=W,top=H,right=0,bottom=0;
    for(let p=0;p<n;p++){
      if(!signal[p]||signal[p]>2)continue;
      let a=0,b=0,solid=0,inside=0,l=W,r=0,u=H,d=0;
      const add=k=>{if(signal[k]===1||signal[k]===2){signal[k]+=2;todo[b++]=k;}};
      add(p);
      while(a<b){
        const k=todo[a++],i=k%W,j=(k/W)|0;
        if(signal[k]===4){
          solid++;
          if(i+L>=x&&i+L<x+w&&j+T>=y&&j+T<y+h)inside++;
        }
        l=Math.min(l,i);r=Math.max(r,i);u=Math.min(u,j);d=Math.max(d,j);
        if(i)add(k-1);if(i<W-1)add(k+1);
        if(j)add(k-W);if(j<H-1)add(k+W);
      }
      if(!inside||inside<solid*.45||l===0||u===0||d===H-1||r===W-1||
        (r-l>line*1.55&&d-u<line*.16)||(d-u>line*1.55&&r-l<line*.16)||
        (r-l>line*.65&&d-u>line*.65&&(b>.92*(r-l+1)*(d-u+1)||solid>.84*(r-l+1)*(d-u+1))))continue;
      used+=inside;
      left=Math.min(left,l);right=Math.max(right,r);top=Math.min(top,u);bottom=Math.max(bottom,d);
      for(let k=0;k<b;k++)mask[todo[k]]=1;
    }
    if(used<core*.90||right-left<w*.25||bottom-top<h*.25)return;
    // Compression can darken isolated pixels in the middle of a glyph.
    // Check adjacency against the original mask, without growing into art.
    const fringe=[];
    for(let j=1;j<H-1;j++)for(let i=1;i<W-1;i++){
      const k=j*W+i;
      if(mask[k]||signal[k]||data[4*k+3]<250)continue;
      const support=mask[k-1]+mask[k+1]+mask[k-W]+mask[k+W];
      if(support<2)continue;
      const pixel=[data[k*4],data[k*4+1],data[k*4+2]],base=bg(i,j);
      if(distance(pixel,base)>35&&inks.some(ink=>distance(pixel,ink)<Math.min(115,.48*distance(base,ink))))fringe.push(k);
    }
    for(const k of fringe)mask[k]=1;
    const tone=bg(W/2,H/2);
    const flatDark=foreign===0&&used===core&&Math.max(...tone)<155&&
      [[0,0],[0,H],[W,0],[W,H]].every(([i,j])=>distance(bg(i,j),tone)<6);
    return cache.result={rect,mask,bg,backing:flatDark?hex(tone):null};
  }
  // Make a sparse, opaque replacement for ink only. Transparent pixels in
  // this canvas never replace the original pixels behind them.
  const captionTiles=new WeakMap();
  function clippedInk(t,pic,detected){
    const clip=intersection(pic.rect,detected.rect);
    if(!clip)return;
    const old=captionTiles.get(pic)?.get(t),key=clip.join(',');
    if(old?.key===key&&old.detected===detected)return old.patch;
    const [x,y,w,h]=clip,[L,T,W]=detected.rect,tile=canvas(w,h),g=ctx(tile);
    const data=g.getImageData(0,0,w,h);
    let count=0;
    for(let j=0;j<h;j++)for(let i=0;i<w;i++){
      const a=i+x-L,b=j+y-T;
      if(!detected.mask[b*W+a])continue;
      const k=4*(j*w+i);
      data.data.set(detected.bg(a,b),k);data.data[k+3]=255;count++;
    }
    if(!count)return;
    g.putImageData(data,0,0);
    const patch={pic,t,tile,rect:clip,seam:!contains(pic,t)};
    if(!captionTiles.has(pic))captionTiles.set(pic,new WeakMap());
    captionTiles.get(pic).set(t,{detected,key,patch});
    return patch;
  }
  // Crop a narrow border only on plain white paper. Every pixel outside
  // the verified ink mask must be white, including a two-pixel gutter.
  function trimWhiteBorder(p){
    const [x,y,w,h]=p.pic.rect,[l,u,a,b]=p.rect;
    const options=[[l===x,l+a-x+2,0],[u===y,u+b-y+2,1],[l+a===x+w,x+w-l+2,2],[u+b===y+h,y+h-u+2,3]];
    const key=[x,y,w,h].join(','),cached=trimCache.get(p);
    if(cached?.key===key)return cached.rect;
    const memo={key};trimCache.set(p,memo);
    for(const [ok,n,side] of options){
      if(!ok||n>(side%2?h:w)*.20)continue;
      const strip=[x+(side===2?w-n:0),y+(side===3?h-n:0),side%2?w:n,side%2?n:h];
      const [L,T,W,H]=strip;
      if(W*H>240000)continue;
      const data=ctx(source).getImageData(...strip).data;
      const tile=ctx(p.tile).getImageData(0,0,a,b).data;
      let empty=true;
      for(let k=0;k<W*H&&empty;k++){
        const i=k%W+L-l,j=((k/W)|0)+T-u;
        const inside=i>=0&&i<a&&j>=0&&j<b;
        const covered=inside&&tile[4*(j*a+i)+3];
        const d=covered?tile:data,offset=covered?4*(j*a+i):4*k;
        empty=d[offset+3]===255&&Math.min(d[offset],d[offset+1],d[offset+2])>=(inside?242:250);
      }
      if(empty)return memo.rect=[x+(side===0?n:0),y+(side===1?n:0),w-(side%2?0:n),h-(side%2?n:0)];
    }
  }
  function recoverCaptions(pics,texts,figures){
    if(outputFormat.value!=='pptx'||!pics.length)return;
    const done=new Set(patches.map(p=>p.t));
    let budget=3500000;
    for(const t of texts){
      if(done.has(t)||!t.recognized||t.uncertain||!t.readText?.trim()||t.readText.includes('□')||t.instruction||
        !t.text.trim()||t.text.includes('□')||t.mergedBy||(t.sx||100)!==100||(t.sy||100)!==100||
        frontBubbles.has(enclosing(figures,t)))continue;
      const layers=pics.filter(pic=>intersection(t.rect,pic.rect));
      if(!layers.length||layers.length>4||layers.some(p=>p.kind!=='image'||p.keepPixels||p.unknownTag))continue;
      if((budget-=t.rect[2]*t.rect[3])<0)break;
      const detected=inspectCaption(t);
      if(!detected||texts.some(q=>q!==t&&intersection(detected.rect,q.rect))||
        figures.some(q=>intersection(t.rect,q.rect)&&!contains(q,t)&&!contains(q,layers[0])))continue;
      const near=pics.filter(p=>intersection(detected.rect,p.rect));
      if(near.some(p=>!layers.includes(p)))continue;
      if(near.some((p,i)=>near.slice(i+1).some(q=>intersection(intersection(detected.rect,p.rect),q.rect)))){
        // A second crop can skim the edge of a speech bubble. Both images
        // use the same source coordinates. Apply the same sparse mask to both.
        const bubble=enclosing(figures,t);
        if(layers.length!==2||!['wedgeEllipseCallout','wedgeRoundRectCallout','cloudCallout','cloud'].includes(bubble?.preset)||
           !layers.some(p=>contains(p,t))||!layers.every(p=>p.recognized&&!p.cropStart&&
             (p.sx||100)===100&&(p.sy||100)===100))continue;
        const overlap=intersection(intersection(t.rect,layers[0].rect),layers[1].rect);
        if(overlap&&overlap[2]*overlap[3]>.12*t.rect[2]*t.rect[3])continue;
      }
      // White letters crossing a dark crop boundary need a backing on
      // the exposed white slide. Never infer it over a table or a shape.
      if(t.boxFill===undefined&&detected.backing&&!grid.count&&!t.manualInk&&
         Math.min(...rgbParts(t.initialInk))>210&&layers.every(pic=>!contains(pic,t))&&
         !figures.some(q=>intersection(detected.rect,q.rect))&&
         !items.some(q=>q.kind==='shape'&&intersection(detected.rect,q.rect))){
        captionBackings.set(t,detected.backing);
      }
      for(const pic of layers){
        const p=clippedInk(t,pic,detected);
        if(p)patches.push(p);
      }
    }
    for(const p of patches){
      if(!p.tile||!p.seam||p.pic.cropStart||grid.count||!p.pic.recognized||
        patches.some(q=>q!==p&&q.pic===p.pic)||overlayCuts.some(q=>q.pic===p.pic)||
        items.some(q=>q!==p.pic&&q!==p.t&&!grid.owns(q)&&intersection(q.rect,p.pic.rect)))continue;
      const rect=trimWhiteBorder(p);
      if(rect)autoTrims.set(p.pic,rect);
    }
  }
  // For patterned photographs the operator can choose a real PowerPoint
  // fill. It moves with the text; no extra shape is inserted.
  function captionControl(r,redraw){
    const colour=E('input',{id:'captionColor'+r.id,type:'color',value:r.boxFill||r.colors?.bg||'#ffffff','aria-label':r.id+' 文字の背景色'});
    const use=E('input',{id:'captionFill'+r.id,type:'checkbox',checked:!!r.boxFill});
    function apply(){
      if(busy)return;
      r.boxFill=use.checked?colour.value:null;
      sourceToggle.value='0';redraw();
    }
    use.addEventListener('change',apply);
    colour.addEventListener('input',()=>{use.checked=true;apply();});
    const node=E('div',{className:'line lp-actions',hidden:true},[E('label',{},[use,E('span',{text:'文字枠を塗りつぶす'})]),colour]);
    captionControls.set(r,{node,colour,use});
    return node;
  }

  function patchCaptions(pics,texts){
    patches=[];autoTrims.clear();captionBackings.clear();
    if(!cropping.correct.checked||!rebuild()||state.analysisReuse||!state.bound)return;
    const hits=([x,y,w,h],[l,u,a,b])=>x<l+a&&l<x+w&&y<u+b&&u<y+h;
    const figures=items.filter(r=>r.kind==='shape'&&!grid.owns(r)&&!isFrame(r));
    for(const t of texts){
      if(!t.recognized||t.uncertain||(t.sx||100)!==100||(t.sy||100)!==100||!t.text.trim()||!t.readText?.trim()||t.readText.includes('□')||t.vertical)continue;
      const [x,y,w,h]=t.rect;
      const around=[x-2,y-2,w+4,h+4];
      if(frontBubbles.has(enclosing(figures,t)))continue;
      const layers=pics.filter(p=>hits(around,p.rect));
      if(layers.length!==1)continue;
      const pic=layers[0],[l,u,a,b]=pic.rect;
      if(pic.keepPixels||pic.kind!=='image')continue;
      // A grouped list may sit behind a separate picture. Restrict correction
      // to the exact intersection with a verified flat, one-colour line.
      const info=typography.info(t);
      if(info?.corner?.pic===pic&&!texts.some(q=>q!==t&&hits(around,q.rect))){
        patches.push(info.corner);continue;
      }
      if(outputFormat.value==='pptx'&&info?.family==='リスト'&&info.measured&&info.lines===1&&
         x<l&&x+w>l&&x+w-l<=w*.4&&y+h>u&&y<u+b&&t.align==='left'&&!t.spans?.length&&
         !t.markers?.length&&!texts.some(q=>q!==t&&hits(around,q.rect))&&
         !figures.some(f=>hits(around,f.rect)&&!contains(f,t))){
        let flat=flatCaption(t);
        // If the lower-right corner meets a photo, estimate the bottom from
        // the unaffected left strip and the right edge from the upper strip.
        if(!flat&&u-y>h*.35&&u<y+h&&w*h<=30000&&w>4*h){
          const stride=Math.min(source.width-x,w+Math.ceil(.33*h));
          const data=ctx(source).getImageData(x,y,stride,h).data;
          const rgb=t.initialInk.slice(1).match(/../g).map(c=>parseInt(c,16));
          let right=0,bottom=0;
          for(let j=0;j<h;j++)for(let i=0;i<stride;i++){
            const k=4*(j*stride+i);
            if(Math.hypot(data[k]-rgb[0],data[k+1]-rgb[1],data[k+2]-rgb[2])>80)continue;
            if(i<l-x)bottom=j+1;
            if(j<u-y)right=Math.max(right,i+1);
          }
          if(bottom>=h*.75&&bottom>u-y&&right>=w&&right<stride&&
             !texts.some(q=>q!==t&&hits([x,y,right,bottom],q.rect)))
            flat=flatCaption({...t,rect:[x,y,right,bottom]});
        }
        if(flat){
          const [px,py,pw,ph]=flat.rect;
          const top=Math.max(py,u),bottom=Math.min(py+ph,u+b);
          const right=Math.min(px+pw,l+a);
          patches.push({pic,t,edge:true,fill:flat.fill,rect:[l,top,right-l,bottom-top]});
          continue;
        }
      }
      if(x-2<l||y-2<u||x+w+2>l+a||y+h+2>u+b||w*h>a*b*.45)continue;
      if(texts.some(q=>q!==t&&hits(t.rect,q.rect))||figures.some(f=>hits(t.rect,f.rect)&&!contains(f,pic)))continue;
      const patch=flatCaption(t);
      if(patch)patches.push({...patch,pic,t});
    }
    recoverCaptions(pics,texts,figures);
    for(const t of texts){
      if(captionFill(t)&&outputFormat.value==='pptx'||!t.text.trim()||frontBubbles.has(enclosing(figures,t)))continue;
      const pic=pics.find(p=>p.kind==='image'&&!p.keepPixels&&contains(p,t));
      if(pic&&!patches.some(p=>p.t===t))warnings.push(pic.id+' 内の '+t.id+' は図版の文字と重なる可能性。画素を保持。必要に応じて文字枠を塗りつぶしてください');
    }
  }
  function applyPatches(g,rect){
    const [x,y,w,h]=rect;
    for(const p of patches){
      const [l,u,a,b]=p.rect;
      if(l<x||u<y||l+a>x+w||u+b>y+h)continue;
      if(autoTrims.has(p.pic))continue;
      if(p.tile)g.drawImage(p.tile,l-x,u-y);
      else if(p.cut)g.clearRect(l-x,u-y,a,b);
      else {g.fillStyle=p.fill;g.fillRect(l-x,u-y,a,b);}
    }
  }
  async function fullPicture(){
    if(!patches.length&&!overlayCuts.length)return png(pictureSource());
    return pictureBytes([0,0,source.width,source.height]);
  }
  function pictureWindow(r,percent){
    const visible=visiblePhoto(r),[x,y,w,h]=visible;
    if(r.kind!=='image'||!percent)return {rect:visible};
    const dx=percent==='full'?source.width:Math.ceil(w*percent/100);
    const dy=percent==='full'?source.height:Math.ceil(h*percent/100);
    const left=Math.min(x,dx),top=Math.min(y,dy);
    const right=Math.min(source.width-x-w,dx),bottom=Math.min(source.height-y-h,dy);
    if(!(left||right||top||bottom))return {rect:visible};
    const width=w+left+right,height=h+top+bottom;
    const ratio=(n,total)=>Math.round(n*100000/total);
    return {rect:[x-left,y-top,width,height],
      crop:{l:ratio(left,width),t:ratio(top,height),r:ratio(right,width),b:ratio(bottom,height)}};
  }
  async function pictureBytes(rect){
    const [,,w,h]=rect,c=canvas(w,h);
    try{ctx(c).drawImage(pictureSource(),...rect,0,0,w,h);applyPatches(ctx(c),rect);if(overlayCuts.length)removeOverlayPixels(ctx(c),rect[0],rect[1]);return await png(c);}
    finally{c.width=0;}
  }
  function cropPanel(redraw){
    const percentages=[0,15,30,50,100];
    const select=E('select',{id:'cropMargin','aria-label':'図版のトリミング用に残す範囲'},
      [E('option',{value:'full',text:'元画像全体を保持'}),...percentages.map(n=>E('option',{value:String(n),text:n?'各辺 ＋'+n+'%':'0%（枠内のみ）'}))]);
    select.value='full';
    const compare=E('button',{id:'cropCompare',type:'button',text:'保存範囲を確認'});
    const info=E('small',{id:'cropInfo'});
    const correct=E('input',{id:'cleanCaptions',type:'checkbox',checked:true});
    correct.addEventListener('change',()=>{if(!busy){sourceToggle.value='0';redraw();}});
    const summary=E('small',{id:'cleanSummary',role:'status'});
    const panel=E('div',{id:'cropPanel',hidden:true},[
      E('strong',{text:'図版のトリミング'}),select,compare,info,
      E('label',{},[correct,E('span',{text:'文字や付箋・吹き出しの二重写りを補正'})]),summary,
      E('style',{text:`#cropPanel{display:flex;flex-wrap:wrap;align-items:center;gap:5px 10px;background:#f3f6fb;color:#214461;padding:7px 11px;border:1px solid #d8e2ef;border-radius:9px;margin:8px 0;font-size:13px}
      #cropPanel[hidden]{display:none!important}#cropPanel select,#cropPanel button{font-size:13px;padding:4px 8px;width:auto;margin:0}
      #cropPanel small{flex-basis:100%;font-size:12px;color:#405c72;font-weight:400}#cropPanel button:hover{background:#e4edfa}`})
    ]);
    const percent=()=>select.value==='full'?'full':percentages.includes(Number(select.value))?Number(select.value):0;
    const option=E('option',{value:'4',text:'図版の保存範囲',hidden:true});
    sourceToggle.append(option);
    let last='0';
    compare.addEventListener('click',()=>{
      if(busy)return;
      if(sourceToggle.value==='4')sourceToggle.value=last;
      else{last=sourceToggle.value;sourceToggle.value='4';}
      redraw();
    });
    select.addEventListener('change',()=>{if(!busy)redraw();});
    function update(){
      option.hidden=panel.hidden=!items.some(r=>r.kind==='image');
      if(panel.hidden&&sourceToggle.value==='4')sourceToggle.value='0';
      const preview=sourceToggle.value==='4';
      compare.textContent=preview?'表示を戻す':'保存範囲を確認';
      info.textContent=(preview?'緑の実線が表示枠、オレンジの破線が保存範囲です。 ':'')+
        (percent()?(percent()==='full'?'元画像全体を共有し、図版の枠内だけ表示します。':'枠外の一部もファイルに残ります。')+' 保存後に「トリミング」で調整できます。':'各図版は枠内の画素だけを保存します。');
    }
    function draw(g){
      if(sourceToggle.value!=='4')return;
      const outline=(rect,colour,dash)=>{
        const {x,y,w,h}=coords({rect});
        g.setLineDash(dash);g.lineWidth=3;g.strokeStyle='#ffffff';g.strokeRect(x,y,w,h);
        g.lineWidth=1.7;g.strokeStyle=colour;g.strokeRect(x,y,w,h);
      };
      g.save();
      for(const r of items)if(r.kind==='image'){
        const outer=pictureWindow(r,percent());
        if(outer.crop)outline(outer.rect,'#d05a00',[6,4]);
      }
      for(const r of items)if(r.kind==='image')outline(visiblePhoto(r),'#00815a',[]);
      g.restore();
    }
    return {panel,select,compare,percent,update,draw,correct,summary};
  }


  // Optional local refinements never change the underlying editing model.
  // Keep source measurements cached separately from manual formatting.
  const ungroup=E('input',{id:'noGroups',type:'checkbox',checked:false});
  const localPaint=E('input',{id:'localPaint',type:'checkbox',checked:false});
  const compactLabels=E('input',{id:'compactLabels',type:'checkbox',checked:false});
  const effectInfo=E('small',{id:'effectInfo',role:'status'});
  const effectPanel=E('details',{id:'effectPanel',hidden:true},[
    E('style',{text:'#effectPanel{border:1px solid #d5e3e4;border-radius:8px;padding:8px 10px;margin:8px 0}#effectPanel summary{cursor:pointer;font-weight:700;color:#15574f}#effectPanel label{display:flex;gap:5px;font-size:13px;align-items:center;margin:6px 0}#effectInfo{display:block;color:#09605a}'}),
    E('summary',{text:'編集しやすい図形・装飾／グループ化'}),
    E('label',{},[ungroup,E('span',{text:'PPTXではグループ化せずに保存（Wordは常に個別）'})]),
    E('div',{className:'lp-actions line'},[
      E('label',{},[compactLabels,E('span',{text:'中央の短い文字を図形に入れて保存'})]),
      E('label',{},[localPaint,E('span',{text:'元画像からグラデーションと黄色の蛍光ペンを推定'})])]),
    E('small',{text:'対象は単独の中央ラベル、四角形・角丸の塗り、横書きの部分色です。推定を外すと手動・読取指定に戻ります。'}),
    effectInfo
  ]);
  ungroup.addEventListener('change',()=>{compactLabels.disabled=ungroup.checked;refresh();});
  for(const control of [compactLabels,localPaint])control.addEventListener('change',()=>{sourceToggle.value='0';refresh();});
  const measuredPaint=new WeakMap();
  function inferred(r){
    if(!localPaint.checked||!source||state.analysisReuse)return null;
    const shape=r.kind==='shape';
    if(shape?(r.transparent||r.gradient||r.paintEdited||!['rect','roundRect'].includes(r.preset)):
      (r.kind!=='text'||r.markEdited||r.vertical||r.replaced||r.text!==r.readText||r.text.includes('\n')||!r.spans?.length||r.markers?.length))return null;
    const key=JSON.stringify([r.kind,r.rect,r.text,r.spans,r.fill]),old=measuredPaint.get(r);
    if(old?.key===key&&old.source===source)return old.value;
    const [x,y,w,h]=r.rect;
    let value=null;
    if(w>=18&&h>=9&&w*h<=3000000){
      const data=ctx(source).getImageData(x,y,w,h).data;
      if(shape){
        // Robust estimate from column/row medians. Reject solid areas, split
        // bands, heavy texture, and inconsistent colours along the other axis.
        for(const axis of ['x','y']){
          const samples=[];
          for(let i=0;i<13;i++){
            const pts=[];
            for(let j=0;j<17;j++){
              const u=.07+i*.86/12,v=.12+j*.76/16;
              const k=(Math.floor((axis==='x'?v:u)*h)*w+Math.floor((axis==='x'?u:v)*w))*4;
              pts.push([data[k],data[k+1],data[k+2]]);
            }
            samples.push([0,1,2].map(c=>pts.map(p=>p[c]).sort((a,b)=>a-b)[8]));
          }
          const line=t=>samples[0].map((v,c)=>v+(samples[12][c]-v)*t);
          const span=distance(samples[0],samples[12]);
          if(span<32||samples.filter((p,i)=>distance(p,line(i/12))<=Math.min(18,5+span*.08)).length<12)continue;
          // At least two thirds of all sampled pixels must agree too.
          let close=0;
          for(let i=0;i<13;i++)for(let j=0;j<17;j++){
            const u=.07+i*.86/12,v=.12+j*.76/16;
            const k=(Math.floor((axis==='x'?v:u)*h)*w+Math.floor((axis==='x'?u:v)*w))*4;
            if(distance([data[k],data[k+1],data[k+2]],line(i/12))<=18)close++;
          }
          if(close<148)continue;
          const paint=t=>hex(line(t).map(v=>Math.min(255,Math.max(0,v))));
          value={fill:paint(-.07/.86),fillTo:paint(1+.07/.86),gradient:axis};break;
        }
      }else{
        // Only decorate existing ranges. Never remove text or infer a new word.
        const cols=new Uint32Array(w);
        for(let i=0;i<w;i++)for(let j=0;j<h;j++){
          const k=(j*w+i)*4;
          if(data[k]>215&&data[k+1]>192&&Math.min(data[k],data[k+1])-data[k+2]>65)cols[i]++;
        }
        const marks=[];
        measure.font='32px "'+font+'","Noto Sans CJK JP",sans-serif';
        const width=measure.measureText(r.text).width||1;
        const share=(a,b)=>{
          let sum=0;
          for(let i=a;i<b;i++)if(cols[i]>=Math.max(2,Math.floor(.12*h)))sum++;
          return sum/Math.max(1,b-a);
        };
        for(const [a,b,ink] of r.spans){
          const rgb=ink.slice(1).match(/../g).map(v=>parseInt(v,16));
          if(rgb[0]>190&&rgb[1]>165&&rgb[2]<160)continue;
          const pos=n=>Math.max(0,Math.min(w,Math.round(w*measure.measureText(r.text.slice(0,n)).width/width)));
          const l=pos(a),u=pos(b);
          if(u-l<h||w-(u-l)<h||share(l,u)<.72)continue;
          if((share(0,l)*l+share(u,w)*(w-u))/(w-u+l)>.20)continue;
          marks.push([a,b,'#ffef75']);
        }
        if(marks.length)value={markers:marks};
      }
    }
    measuredPaint.set(r,{key,value,source});return value;
  }
  const backgroundMode=E('select',{id:'backgroundMode','aria-label':'スライドの背景'},[
    E('option',{value:'white',text:'白紙から再構成'}),
    E('option',{value:'source',text:'元画像を背景に残す'})
  ]);
  backgroundMode.value='white';
  function rebuild(){return backgroundMode.value==='white'&&(items.length>0||grid.count>0);}
  function pictureSource(){return rebuild()?source:clean||source;}
  // A tall OCR box can stick out above and below a dark heading band.
  // Require a unique matching band, ink and background in the actual image.
  function backingBand(t,shapes){
    if(outputFormat.value!=='pptx'||!rebuild()||!state.bound||state.analysisReuse||!t.recognized||
       t.uncertain||t.manualInk||t.vertical||t.replaced||/\n/.test(t.text)||!/^#[a-f\d]{6}$/i.test(t.ink))return;
    const ink=rgbParts(t.ink);
    if(Math.min(...ink)<205)return;
    const [x,y,w,h]=t.rect,cy=y+h/2;
    if(w<h*1.6||h<10)return;
    const matches=shapes.filter(s=>{
      if(s.kind!=='shape'||!s.recognized||s.paintEdited||s.transparent||s.gradient||isFrame(s)||
         !['rect','roundRect'].includes(s.preset))return false;
      const [l,u,a,b]=s.rect;
      return x>=l&&x+w<=l+a&&a>=b*2&&b<h&&b>=h*.65&&Math.abs(cy-u-b/2)<=b*.13&&
        Math.max(...rgbParts(s.fill))<195;
    });
    if(matches.length!==1)return;
    const r=matches[0],[,top,,height]=r.rect,fill=rgbParts(r.fill);
    if(w*height>400000)return;
    const data=ctx(source).getImageData(x,top,w,height).data;
    let bg=0,fg=0;
    for(let i=0;i<data.length;i+=4){
      if(data[i+3]<245)continue;
      if(Math.hypot(data[i]-fill[0],data[i+1]-fill[1],data[i+2]-fill[2])<36)bg++;
      else if(Math.hypot(data[i]-ink[0],data[i+1]-ink[1],data[i+2]-ink[2])<36)fg++;
    }
    if(bg>w*height*.48&&fg>w*height*.01)return r;
  }
  function textInk(r){
    if(r.kind==='text'&&!r.manualInk&&simpleBox(r)){
      const fill=r.unknownClear?'#ffffff':r.declaredFill||r.colors.fill;
      const [red,green,blue]=fill.slice(1).match(/../g).map(v=>parseInt(v,16));
      return r.unknownInk||(red*.2126+green*.7152+blue*.0722>148?'#182937':'#ffffff');
    }
    if((outputFormat.value==='pptx'&&captionFill(r))||!rebuild()||r.manualInk||r.kind!=='text'||typography.info(r)?.band)return r.ink;
    // Light text that lost a dark backing would disappear on the new paper.
    // A coloured shape or a photograph supplies its own backing.
    const visible=items.filter(q=>!q.sourceHint&&!q.posterBase||!grid.owns(q));
    let parent=enclosing(visible,r);
    while(parent){if(!parent.transparent)return r.ink;parent=enclosing(visible,parent);}
    if(items.some(q=>q.kind==='image'&&contains(q,r)))return r.ink;
    const [red,green,blue]=r.ink.slice(1).match(/../g).map(s=>parseInt(s,16));
    return red*.2126+green*.7152+blue*.0722>210?'#203746':r.ink;
  }


  function coords(r){const [x,y,w,h]=r.rect;return {x:x*scale,y:y*height/source.height,w:w*scale,h:h*height/source.height};}
  // Typography is a derived view. Never change the OCR records, user rectangles or text.
  // Match the right-to-left columns of DrawingML eaVert. Only the preview
  // rotates individual non-CJK runs. The file keeps ordinary Unicode text.
  const graphemes=typeof Intl.Segmenter==='function'?new Intl.Segmenter('ja',{granularity:'grapheme'}):null;
  function verticalGlyphs(text){
    const units=graphemes?Array.from(graphemes.segment(text),p=>p.segment):Array.from(text);
    const glyphs=[];
    let latin='';
    for(const unit of units){
      if(/^[\u0020-\u007e]$/.test(unit)){
        latin+=unit;
        continue;
      }
      if(latin){glyphs.push({text:latin,rotate:true,latin:true});latin='';}
      glyphs.push({text:unit,rotate:'「」『』（）［］【】〈〉《》〔〕ー―…〜～'.includes(unit)});
    }
    if(latin)glyphs.push({text:latin,rotate:true,latin:true});
    return glyphs;
  }
  function verticalLength(g,text,px){
    let length=0;
    for(const glyph of verticalGlyphs(text)){
      length+=glyph.latin?g.measureText(glyph.text).width:px;
    }
    return length;
  }
  function verticalSize(r,box){
    const columns=r.text.split(/\r\n?|\n/);
    measure.font=(r.bold?'bold ':'')+'100px "'+font+'","Noto Sans CJK JP",sans-serif';
    let length=100;
    for(const column of columns)length=Math.max(length,verticalLength(measure,column,100));
    const byWidth=box.w/(columns.length*1.22);
    const byHeight=box.h*96/length;
    return Math.max(1,Math.min(400,Math.floor(7.5*Math.min(byWidth,byHeight))/10));
  }
  function verticalFrame(r,size){
    if(!r.vertical)return {};
    if(r.align!=='right')return {vertical:true};
    // Some viewers bottom-align only within the longest column. Give that
    // column the unused space above it, preserving the editable box.
    const px=size*4/3;
    measure.font=(r.bold?'bold ':'')+px+'px "'+font+'","Noto Sans CJK JP",sans-serif';
    let longest=0;
    for(const column of r.text.split(/\r\n?|\n/)){
      longest=Math.max(longest,verticalLength(measure,column,px));
    }
    const topInset=Math.max(0,typography.box(r).h-longest);
    return {vertical:true,topInset};
  }
  function drawVertical(g,r,ink,box,px){
    const columns=styledLines(r.text,r.spans,ink,r.markers);
    const baseFont=g.font;
    g.save();
    g.textAlign='center';
    g.textBaseline='middle';
    columns.forEach((runs,i)=>{
      const x=box.x+box.w/2+((columns.length-1)/2-i)*px*1.2;
      const glyphs=[];
      let length=0;
      for(const [text,color,bold,marker] of runs){
        g.font=bold&&!r.bold?'bold '+baseFont:baseFont;
        for(const glyph of verticalGlyphs(text)){
          const advance=glyph.latin?g.measureText(glyph.text).width:px;
          glyphs.push({...glyph,advance,color,marker,font:g.font});
          length+=advance;
        }
      }
      const offset=r.align==='center'?.5:r.align==='right'?1:0;
      let y=box.y+(box.h-length)*offset;
      for(const glyph of glyphs){
        g.font=glyph.font;
        if(glyph.marker){g.fillStyle=glyph.marker;g.fillRect(x-px*.55,y,px*1.1,glyph.advance);}
        g.fillStyle=glyph.color;
        g.save();
        g.translate(x,y+glyph.advance/2);
        if(glyph.rotate)g.rotate(Math.PI/2);
        if('、。，．'.includes(glyph.text))g.translate(px*.55,-px*.55);
        g.fillText(glyph.text,0,0);
        g.restore();
        y+=glyph.advance;
      }
    });
    g.restore();
  }
  function fontPanel(redraw){
    const proof=new Map();
    const cache=new WeakMap(),fields=new WeakMap(),results=new WeakMap();
    const median=a=>{a.sort((a,b)=>a-b);return a.length?(a[a.length>>1]+a[(a.length-1)>>1])/2:0;};
    const clampPt=p=>Math.max(1,Math.min(400,Math.floor(p*10+.00001)/10));
    function select(id,options,value){
      const s=E('select',{id},options.map(([value,text])=>E('option',{value,text})));
      s.value=value;return s;
    }
    const axes=[['All','全体',80,150],['Title','見出し',100,150],['Body','本文',80,130]].map(([key,text,min,max])=>{
      const input=E('input',{id:'font'+key,type:'range',min,max,step:1,value:'100','aria-label':text+'の文字サイズ'}),value=E('strong',{text:'100%'});
      input.addEventListener('input',redraw);
      return {input,value,node:E('label',{text},[input,value])};
    });
    const scan=E('input',{type:'checkbox',id:'fontScan',checked:true}),group=E('input',{type:'checkbox',id:'fontGroup',checked:true});
    const uniform=E('input',{type:'checkbox',id:'fontUniform',checked:false,'aria-describedby':'fontUniformInfo'});
    const uniformInfo=E('small',{id:'fontUniformInfo',role:'status'});
    const uniformPanel=E('div',{id:'fontUniformPanel'},[
      E('style',{text:'#fontUniformPanel:not([hidden]){display:flex;align-items:center;flex-wrap:wrap;gap:4px 12px;margin:4px 0;flex-basis:100%;color:#124e47}#fontUniformPanel label{display:flex;align-items:center;gap:7px;cursor:pointer;font-size:14px;font-weight:650}#fontUniformPanel input{margin:0;min-height:0;width:16px;height:16px;accent-color:#076b59}#fontUniformInfo{font-size:12px;line-height:1.5;color:#405e66}'}),
      E('label',{},[uniform,E('span',{text:'本文の文字サイズをそろえる'})]),uniformInfo]);
    const explanation='読取前にオンにするとAIも判定します。読取後も切り替えられます。';
    uniformInfo.textContent=explanation;
    let changed=()=>{};
    uniform.addEventListener('change',()=>{
      pptSizeGroups=uniform.checked;
      uniformInfo.textContent=uniform.checked?'同じ段落や箇条書きの小さな差を補正します。':explanation;
      changed();redraw();
    });
    const minimum=select('fontMin',[['0','なし'],['6','6 pt'],['8','8 pt'],['10','10 pt'],['custom','指定…']],'0');
    const custom=E('input',{type:'number',value:'9',min:1,max:400,step:.1,hidden:true,'aria-label':'下限の指定（pt）',id:'fontCustom'});
    const reset=E('button',{type:'button',id:'fontReset',text:'個別指定も自動に戻す'}),summary=E('summary',{text:'文字サイズ'}),note=E('small');
    for(const el of [scan,group,minimum])el.addEventListener('change',redraw);
    custom.addEventListener('input',redraw);
    reset.addEventListener('click',()=>{
      for(const a of axes)a.input.value='100';
      minimum.value='0';custom.value='9';scan.checked=group.checked=true;
      if(uniform.checked&&!uniform.disabled){uniform.checked=pptSizeGroups=false;changed();}
      for(const r of items){
        r.size=null;r.fontRole='auto';
        const f=fields.get(r);if(f){f.pt.value='';f.role.value='auto';}
      }
      redraw();
    });
    const panel=E('details',{id:'fontPanel',hidden:true},[summary,
      E('div',{className:'fontAxes'},axes.map(a=>a.node)),
      E('div',{className:'fontLine'},[E('label',{text:'下限'},[minimum,custom]),E('label',{},[scan,E('span',{text:'元画像で再測定'})]),E('label',{},[group,E('span',{text:'見出し・リストの文字サイズを揃える'})]),reset]),
      note,E('small',{text:'全体倍率と見出し・本文の倍率を掛け合わせます。枠に収まる範囲で調整します。各文字の pt 指定を優先し、表は表の書式を使います。'}),
      E('style',{text:`#fontPanel{margin:8px 0;padding:7px 11px;background:#f4f9f8;color:#163d43;border:1px solid #c6dcd9;border-radius:9px;font-size:13px}
      #fontPanel summary{cursor:pointer;font-weight:650;color:#126155}
      #fontPanel small{display:block;line-height:1.55;margin-top:4px}
      .fontLine,.fontAxes,.fontAxes label,.fontLine label{display:flex;align-items:center;gap:6px;flex-wrap:wrap;font-size:12px;margin:4px 0}
      .fontLine[hidden]{display:none}.fontAxes label{flex:1 1 155px;flex-wrap:nowrap}
      .fontAxes input[type=range]{width:70px;min-width:52px;flex:1;accent-color:#097968;padding:0;margin:0;height:22px}
      .fontAxes strong{width:38px;text-align:right}.fontLine select,.fontLine button,.fontLine input{margin:0;padding:4px 6px;font-size:12px;width:auto;min-height:0}
      .fontLine input[type=number]{width:70px}.fontLine input[type=checkbox]{accent-color:#097968}.fontLine small{color:#415b65}`})]);
    function row(r){
      const pt=E('input',{type:'number',min:1,max:400,step:.1,value:r.size??'',title:'文字サイズ（pt、空欄で自動）','aria-label':r.id+' の文字サイズ（pt）'});
      const role=select('fontRole'+r.id,[['auto','自動判定'],['title','見出し'],['body','本文']],r.fontRole||'auto');
      role.title='倍率の区分';const status=E('small');
      role.addEventListener('change',()=>{r.fontRole=role.value;redraw();});
      pt.addEventListener('input',()=>{r.size=pt.value===''?null:Number(pt.value);redraw();});
      const direction=select('textDirection'+r.id,[['horizontal','横書き'],['vertical','縦書き']],r.vertical?'vertical':'horizontal');
      direction.setAttribute?.('aria-label',r.id+' の文字方向');
      const alignment=select('textAlign'+r.id,[],r.align);
      alignment.setAttribute?.('aria-label',r.id+' の文字揃え');
      const columnHint=E('small',{text:'改行すると左の列へ移ります。'});
      function syncDirection(){
        const labels=r.vertical?['上寄せ','中央','下寄せ']:['左寄せ','中央','右寄せ'];
        alignment.replaceChildren(...['left','center','right'].map((value,i)=>E('option',{value,text:labels[i]})));
        alignment.value=r.align||'left';
        columnHint.hidden=!r.vertical;
      }
      direction.addEventListener('change',()=>{
        r.vertical=direction.value==='vertical';
        syncDirection();
        redraw();
      });
      alignment.addEventListener('change',()=>{r.align=alignment.value;redraw();});
      syncDirection();
      fields.set(r,{pt,role,status});
      return E('div',{className:'fontLine'},[direction,alignment,role,E('label',{text:'pt'},[pt]),status,columnHint]);
    }
    // Recover type size from independent line bands, without moving or splitting text.
    function lineMetrics(data,stride,w,h,lines,red,green,blue,accents){
      const pitch=h/lines.length;
      if(lines.length>16||pitch<10||lines.some(s=>s.trim().length<2))return;
      const bands=[],gap=Math.max(1,Math.floor(pitch*.055));
      let active;
      for(let y=0;y<h;y++){
        let left=w,right=-1,n=0;
        for(let x=0,k=4*y*stride;x<w;x++,k+=4){
          if(data[k+3]<150)continue;
          if(Math.max(Math.abs(red-data[k]),Math.abs(green-data[k+1]),Math.abs(blue-data[k+2]))>64){
            let match=false;
            for(const c of accents){
              if(Math.max(Math.abs(c[0]-data[k]),Math.abs(c[1]-data[k+1]),Math.abs(c[2]-data[k+2]))<=54){match=true;break;}
            }
            if(!match)continue;
          }
          left=Math.min(left,x);right=x;n++;
        }
        if(n>w*.85)return;
        if(n<Math.max(2,Math.min(w*.01,pitch*.16)))continue;
        if(!active||y-active.last>gap+1){
          active={start:y,left:w,right:0,n:0};bands.push(active);
        }
        active.last=y;active.n+=n;
        active.left=Math.min(active.left,left);active.right=Math.max(active.right,right);
      }
      const valid=bands.filter(b=>b.last-b.start>=2);
      if(valid.length!==lines.length)return;
      const estimates=[];
      for(const [i,b] of valid.entries()){
        const ink=b.last-b.start+1,span=b.right-b.left+1;
        if(ink<Math.max(7,pitch*.28)||ink>pitch*.98||b.n<ink*span*.055||b.n>ink*span*.66)return;
        const s=lines[i].trim(),m=measure.measureText(s);
        const glyph=m.actualBoundingBoxAscent+m.actualBoundingBoxDescent;
        if(!(glyph>=50&&glyph<=120&&m.width>=145))return;
        const byHeight=ink*100/glyph,byWidth=span*100/m.width;
        if(byWidth/byHeight<.79||byWidth/byHeight>1.17)return;
        estimates.push(byHeight*.55+byWidth*.45);
      }
      const pt=median(estimates.slice());
      if(lines.length>=2&&lines.length<=12){
        const varied=Math.max(...estimates)>Math.min(...estimates)*1.23;
        const placement=valid.map(b=>{
          const l=b.left,r=w-1-b.right;
          return Math.abs(l-r)<w*.055&&Math.min(l,r)>w*.12?'center':
            l<w*.065&&r>w*.17?'left':r<w*.065&&l>w*.17?'right':'';
        });
        const mixed=new Set(placement.filter(Boolean)).size>=2;
        if(varied||mixed)return {pt,rows:estimates.map((px,i)=>({size:varied?toPoint(px):0,align:mixed?placement[i]:''}))};
      }
      if(estimates.some(v=>Math.abs(v-pt)>.13*pt))return;
      return pt;
    }
    // Measure one row only. A matching background, solid rules, separated objects
    // and multiple plausible rows are insufficient evidence for extending a box.
    function pixels(r,limitX,limitY,em){
      const [x,y,w,h]=r.rect;
      if(!scan.checked||!r.recognized||r.replaced||r.text!==r.readText||state.analysisReuse||w<12||h<9||w*h>900000||em<1.45||!/^#[a-f\d]{6}$/i.test(r.ink))return;
      const W=Math.floor(Math.min(w*1.37,limitX-x)),H=Math.floor(Math.min(h*1.37,limitY-y));
      if(x+w>source.width||y+h>source.height)return;
      const fixed=W<w||H<h||/[\r\n]/.test(r.text);
      const sw=fixed?w:W,sh=fixed?h:H;
      const colors=outputFormat.value==='pptx'?[...new Set((r.spans||[]).map(v=>v[2]).filter(c=>c!==r.ink&&/^#[a-f0-9]{6}$/i.test(c)))].slice(0,4):[];
      const key=[x,y,w,h,W,H,r.ink,r.text,r.bold,...colors].join('|');
      const old=cache.get(r);if(old?.key===key&&old.source===source)return old.value;
      const entry={key,source};cache.set(r,entry);
      const data=ctx(source).getImageData(x,y,sw,sh).data;
      const [red,green,blue]=r.ink.slice(1).match(/../g).map(v=>parseInt(v,16));
      const accents=colors.map(c=>c.slice(1).match(/../g).map(v=>parseInt(v,16)));
      const observed=lineMetrics(data,sw,w,h,r.text.split(/\r\n?|\n/),red,green,blue,accents);
      if(observed)entry.value={rect:r.rect,estimate:observed.pt||observed,rows:observed.rows};
      if(fixed||observed&&accents.length)return entry.value;
      const mask=new Uint8Array(W*H),rows=new Uint32Array(H);
      for(let j=0,k=0;j<H;j++)for(let i=0;i<W;i++,k+=4){
        if(data[k+3]>130&&Math.abs(red-data[k])<72&&Math.abs(green-data[k+1])<72&&Math.abs(blue-data[k+2])<72){
          mask[j*W+i]=1;if(i<w)rows[j]++;
        }
      }
      let first=-1,end=-1,score=0;
      const gap=Math.max(1,Math.floor(h*.08)),threshold=Math.max(2,Math.ceil(Math.min(w,h*em)*.019));
      for(let j=0;j<h;j++){
        if(rows[j]<threshold||rows[j]>.86*w)continue;
        let start=j,last=j,count=0;
        for(;j<H&&j-last<=gap+1;j++){
          if(rows[j]>.86*w)break;
          if(rows[j]>=threshold){last=j;if(j<h)count+=rows[j];}
        }
        if(count>score){score=count;first=start;end=last+1;}
        j--;
      }
      const ink=end-first;
      if(first>=0){
        let other=0;
        for(let j=0;j<h;j++)if((j<first-gap||j>end+gap)&&rows[j]>=threshold)other+=rows[j];
        if(other>score*.27)return entry.value;
      }
      if(first<0||first>h*.42||ink<h*.47||ink>h*1.3||end<h*.56||score>w*ink*.61||score<w*ink*.025)return entry.value;
      const cols=new Uint32Array(W);
      for(let j=first;j<end;j++)for(let i=0;i<W;i++)cols[i]+=mask[j*W+i];
      let left=-1,right=0,used=0;
      for(let i=0;i<W;i++){
        if(cols[i]<Math.max(1,Math.floor(ink*.075)))continue;
        if(i>=w&&(!right||i-right>ink*.52))break;
        if(left<0)left=i;
        right=i+1;used++;
      }
      const estimate=ink*(/[ぁ-鿿]/.test(r.text)?1.09:1.27);
      const ratio=(right-left)/(estimate*em);
      if(used<Math.min(w,estimate*em)*.32||ratio<.65||ratio>1.32)return entry.value;
      let width=w,height=h;
      if((r.sx||100)===100&&right>=w*.96&&left<h*.65&&estimate*em>w*.95)
        width=Math.min(W,Math.max(w,Math.ceil(Math.min(right+ink*.36,estimate*em*1.055+left))));
      if((r.sy||100)===100&&end>=h*.92&&estimate*1.2>h)
        height=Math.min(H,Math.max(h,Math.ceil(Math.min(estimate*1.22,end+ink*.17))));
      if(observed&&width===w&&height===h)return entry.value;
      return entry.value={rect:[x,y,width,height],estimate};
    }
    // Look for independent list columns and repeated panels. No text matching.
    function harmonize(records,rows){
      if(!scan.checked||!group.checked||state.analysisReuse||outputFormat.value!=='pptx')return 0;
      const candidates=records.filter(({r})=>!r.vertical&&r.recognized&&!r.replaced&&r.readText===r.text&&
        r.size==null&&(!r.fontRole||r.fontRole==='auto')&&r.text.trim().length>=2);
      const eligible=new Set(candidates);
      function cohort(list){
        const seen=list.filter(t=>t.measured);
        if(seen.length<3||seen.length<list.length*.55)return;
        const mid=median(seen.map(t=>t.raw));
        const reliable=seen.filter(t=>Math.abs(t.raw-mid)<=mid*.115);
        if(reliable.length<3||reliable.length<seen.length*.75)return;
        // One narrow label must not shrink the entire group.
        const pt=median(reliable.map(t=>Math.min(t.raw,t.cap)));
        const members=list.filter(t=>t.measured?reliable.includes(t):
          t.raw>=pt*.55&&t.raw<=pt*1.55&&t.cap>=pt*.89);
        return {pt,members,first:list[0]};
      }
      const columns=[];
      for(const t of candidates.slice().sort((a,b)=>a.y-b.y||a.x-b.x)){
        const anchor=q=>q.x+(q.r.align==='left'?0:q.r.align==='center'?q.w/2:q.w);
        const col=columns.find(list=>{
          const a=list[0],prev=list.at(-1),step=t.y-prev.y;
          return a.parent===t.parent&&t.role===a.role&&a.r.align===t.r.align&&a.r.bold===t.r.bold&&
            a.lines===t.lines&&a.r.ink===t.r.ink&&Math.abs(anchor(t)-anchor(a))<=a.line*.32&&
            Math.abs(t.line-a.line)<=a.line*.17&&step>=prev.h*.97&&step<=prev.h*2.8&&
            (list.length<2||Math.abs(step-(list[1].y-a.y))<=step*.24);
        });
        if(col)col.push(t);else columns.push([t]);
      }
      let count=0;
      const sets=columns.map(cohort).filter(Boolean);
      for(const s of sets){
        const a=s.first;
        const peers=sets.filter(o=>{
          const b=o.first;
          return a.role===b.role&&a.r.bold===b.r.bold&&a.lines===b.lines&&a.r.align===b.r.align&&
            Math.abs(a.y-b.y)<a.line*.45&&Math.abs(a.line-b.line)<a.line*.12&&Math.abs(o.pt-s.pt)<s.pt*.065;
        });
        const pt=median(peers.map(o=>o.pt));
        for(const t of s.members){t.common=pt;t.family='リスト';}
        count++;
      }
      for(const row of rows){
        const list=row.filter(t=>eligible.has(t)&&!t.family&&t.parent);
        if(list.length<3||new Set(list.map(t=>t.parent)).size!==list.length)continue;
        const a=list[0];
        if(list.some(t=>t.role!==a.role||Math.abs(t.y-t.parent[1]-(a.y-a.parent[1]))>a.line*.4))continue;
        const set=cohort(list);
        if(set)for(const t of set.members){t.common=set.pt;t.family='反復枠';}
      }
      return count;
    }
    // Small native tracking adjustments on plain Japanese labels only.
    function fitLabel(t,target){
      const {r,box}=t;
      if(!t.family||target<=t.cap||target>t.cap*1.08||target>box.h*.75/1.12||
         t.lines!==1||r.spans?.length||r.markers?.length||!/^([ぁ-ヿ一-龯々ー]{5,})$/u.test(r.text))return;
      const gaps=Array.from(r.text).length-1;
      const shrink=Math.ceil((target*t.em-box.w*.735)*100/gaps);
      if(shrink>0&&shrink<=target*5.5){
        t.spacing=-shrink;t.cap=target;
      }
    }
    // Group by nearby baselines, not text content. A model hint can justify
    // two adjacent lines, but it never overrides layout or manual edits.
    function alignBodies(records){
      const stats={sets:0,changed:0,ai:0,example:''};
      const lists=[];
      const anchor=t=>t.x+(t.r.align==='center'?t.w/2:t.r.align==='right'?t.w:0);
      const eligible=t=>{
        const r=t.r;
        return r.recognized&&!r.vertical&&!r.uncertain&&!r.replaced&&r.size==null&&!t.spacing&&
          (!r.fontRole||r.fontRole==='auto')&&r.readText===r.text&&r.text.trim().length>=2&&
          !/^keep$/i.test(r.sizeGroup)&&t.role==='body'&&t.finalPt>0&&!r.manualInk;
      };
      const closeInk=(a,b)=>a===b||(/^#[a-f0-9]{6}$/i.test(a)&&/^#[a-f0-9]{6}$/i.test(b)&&
        [1,3,5].every(i=>Math.abs(parseInt(a.slice(i,i+2),16)-parseInt(b.slice(i,i+2),16))<=20));
      for(const t of records.slice().sort((a,b)=>a.y-b.y||a.x-b.x)){
        if(!eligible(t))continue;
        const tag=t.r.sizeGroup;
        const col=lists.find(list=>{
          const a=list[0],prev=list.at(-1),gap=t.y-prev.y-prev.h;
          const line=Math.min(a.h/a.lines,t.h/t.lines);
          if(t.parent!==a.parent||tag!==a.r.sizeGroup||a.r.bold!==t.r.bold||
            a.r.align!==t.r.align||!closeInk(a.r.ink,t.r.ink)||
            Math.abs(anchor(t)-anchor(a))>line*(tag?1.5:.65)||
            Math.abs(t.h/t.lines-a.h/a.lines)>line*(tag ? .30 : .20)||
            gap<-.32*line||gap>line*(tag?1.7:1.05))return false;
          // Never skip an intervening heading, manually edited line, or note.
          if(records.some(b=>b!==t&&b!==prev&&b.y>prev.y+prev.h*.5&&b.y+b.h*.5<t.y&&
            b.x<Math.min(prev.x+prev.w,t.x+t.w)&&b.x+b.w>Math.max(prev.x,t.x)))return false;
          const sizes=list.map(o=>o.finalPt).concat(t.finalPt);
          return Math.max(...sizes)-Math.min(...sizes)<=Math.min(tag?1.25:1,Math.min(...sizes)*(tag ? .10 : .075))+.00001;
        });
        if(col)col.push(t);else lists.push([t]);
      }
      for(const list of lists){
        const guided=!!list[0].r.sizeGroup;
        if(list.length<(guided?2:3))continue;
        const before=list.map(t=>t.finalPt),target=Math.min(Math.round(median(before.slice())*10)/10,...list.map(t=>t.cap));
        const changed=list.filter(t=>t.finalPt!==target);
        if(!changed.length)continue;
        stats.sets++;if(guided)stats.ai++;
        stats.changed+=changed.length;
        if(!stats.example)stats.example=[...new Set(before)].slice(0,3).join(' / ')+' → '+target+' pt';
        for(const t of changed){t.normalized=true;t.autoPt=t.finalPt=target;}
      }
      return stats;
    }
    function compute(texts){
      panel.hidden=!texts.length;custom.hidden=minimum.value!=='custom';
      for(const a of axes)a.value.textContent=a.input.value+'%';
      const valid=custom.hidden||(+custom.value>=1&&+custom.value<=400);
      const min=custom.hidden?+minimum.value:valid?+custom.value:0;
      const shapes=items.filter(r=>r.kind==='shape'&&!grid.owns(r));
      const neighbors=items.filter(r=>!grid.owns(r)&&['text','image','shape','keep'].includes(r.kind));
      const records=texts.map(r=>{
        const [x,y,w,h]=r.rect,lines=r.text.split(/\r\n?|\n/),line=(r.vertical?w:h)/lines.length;
        measure.font=(r.bold?'bold ':'')+'100px "'+font+'","Noto Sans CJK JP",sans-serif';
        let em=.01;for(const s of lines)em=Math.max(em,measure.measureText(s).width/100);
        const owner=enclosing(shapes,r),band=owner?null:backingBand(r,shapes);
        const parent=(owner||band)?.rect;
        let limitX=source.width,limitY=source.height;
        if(parent){limitX=Math.min(limitX,parent[0]+parent[2]);limitY=Math.min(limitY,parent[1]+parent[3]);}
        for(const q of neighbors){
          if(q===r||q.kind==='shape'&&contains(q,r))continue;
          const [a,b,u,v]=q.rect;
          if(a>=x+w*.9&&b<y+h*1.37&&b+v>y)limitX=Math.min(limitX,a);
          if(b>=y+h*.9&&a<x+w*1.37&&a+u>x)limitY=Math.min(limitY,b);
        }
        const sample=r.vertical?null:(scan.checked&&group.checked&&captionCorner(r,neighbors,em))||pixels(r,limitX,limitY,em);
        const rect=sample?.rect||(band?[x,band.rect[1],w,band.rect[3]]:r.rect),box=coords({rect});
        // Give centred multiline text a little room for Office font substitution.
        // Keep the anchor, parent margins and original manual sizing intact.
        if(parent&&group.checked&&scan.checked&&(r.sx||100)===100&&lines.length>1&&r.align==='center'&&!r.vertical&&r.recognized&&r.size==null&&
           !r.replaced&&r.readText===r.text&&w>parent[2]*.73&&outputFormat.value==='pptx'){
          const room=Math.min(x-parent[0],parent[0]+parent[2]-x-w)-parent[2]*.025;
          const d=Math.min(room,w*.065);
          if(d>0&&!neighbors.some(q=>q!==r&&!contains(q,r)&&q.rect[1]<y+h&&q.rect[1]+q.rect[3]>y&&
            q.rect[0]<x+w+d&&q.rect[0]+q.rect[2]>x-d)){
            box.x-=d*scale;box.w+=2*d*scale;
          }
        }
        const cap=r.vertical?verticalSize(r,box):clampPt(.75*Math.min(box.h/(1.12*lines.length),box.w*.98/em));
        const hint=scan.checked&&r.recognized&&!r.replaced&&r.readText===r.text&&!state.analysisReuse&&r.hintPx>=line*(band ? .30 : .5)&&r.hintPx<=line*1.15?r.hintPx:0;
        const raw=sample?sample.estimate*.75*scale:hint?hint*.75*scale:r.vertical?cap:fit(r);
        const t={r,band,x,y,w,h,line:r.vertical?line:rect[3]/lines.length,lines:lines.length,parent,box,rect,cap,raw,em,autoRows:sample?.rows,corner:sample?.corner,measured:!!sample};
        results.set(r,t);return t;
      });
      const typical=median(records.filter(t=>t.r.text.trim().length>1).map(t=>t.line));
      const rows=[];
      for(const t of records.slice().sort((a,b)=>a.y-b.y||a.x-b.x)){
        const {r,x,y,w,h,parent:p}=t;
        const automatic=!r.fontRole||r.fontRole==='auto';
        t.role=automatic?(t.line>typical*1.24||r.bold&&p&&y-p[1]<h*.9&&p[2]>h*3?'title':'body'):r.fontRole;
        if(r.vertical||!r.recognized||r.text.trim().length<2)continue;
        const match=rows.find(row=>{
          const a=row[0],b=a.parent;
          return r.bold===a.r.bold&&r.align===a.r.align&&t.lines===a.lines&&
            Math.abs(y-a.y)<=Math.min(h,a.h)*.22&&Math.abs(h-a.h)<=Math.min(h,a.h)*.19&&
            row.every(o=>x>=o.x+o.w||x+w<=o.x)&&
            ((!p&&!b)||(p&&b&&Math.abs(p[2]-b[2])<=b[2]*.28&&Math.abs(p[3]-b[3])<=b[3]*.22&&Math.abs(p[1]-b[1])<h*.5));
        });
        if(match)match.push(t);else rows.push([t]);
      }
      let groups=0,limited=0;
      for(const row of rows){
        if(row.length<3)continue;
        const first=row[0],step=median(row.slice(1).map((t,i)=>t.x-row[i].x));
        if((!first.parent||row.every(t=>t.parent===first.parent))&&!row.slice(1).every((t,i)=>Math.abs(t.x-row[i].x-step)<step*.25))continue;
        const middle=median(row.map(t=>t.raw));
        const similar=row.filter(t=>Math.abs(t.raw-middle)<=middle*.27);
        if(similar.length<3)continue;
        if(first.r.bold&&first.lines===1&&first.line>=typical*.91&&(!first.parent||first.y-first.parent[1]<first.h))
          for(const t of similar)if(!t.r.fontRole||t.r.fontRole==='auto')t.role='title';
        if(!group.checked)continue;
        for(const role of ['title','body']){
          const same=similar.filter(t=>t.role===role&&t.r.size==null);
          if(same.length<3)continue;
          const measured=same.filter(t=>t.measured);
          const trust=outputFormat.value==='pptx'&&measured.length>=2;
          const pt=median((trust?measured:same).map(t=>t.raw));
          for(const t of same)if(!trust||!t.measured||Math.abs(t.raw-pt)<=pt*.12)t.common=pt;
          groups++;
        }
      }
      groups+=harmonize(records,rows);
      for(const t of records){
        const r=t.r,ratio=+axes[0].input.value*+axes[t.role==='title'?1:2].input.value/10000;
        const target=clampPt(Math.max(min,(t.common??t.raw)*ratio));
        if(ratio===1&&min<=t.common)fitLabel(t,target);
        t.autoPt=Math.min(t.cap,target);
        t.finalPt=r.size??t.autoPt;
        t.limited=r.size==null&&target>t.cap;
        if(t.limited)limited++;
      }
      uniformPanel.hidden=outputFormat.value!=='pptx';
      const aligned=uniform.checked&&!uniformPanel.hidden&&!state.analysisReuse?alignBodies(records):null;
      uniformInfo.textContent=!uniform.checked?explanation:state.analysisReuse?'別画像の読取結果を再利用しているため補正しません。':
        !records.length?'横書きの本文が対象です。表のセルと縦書きは維持します。':
        aligned.changed?aligned.changed+'件を補正（'+aligned.sets+'組'+(aligned.ai?'・AI指定 '+aligned.ai+'組':'・配置から判定')+'）。'+aligned.example:
        'そろえる必要のある本文は見つかりませんでした。';
      for(const t of records){
        const r=t.r;
        const correction=proof.get(r);
        if(correction&&!hasRich(r)&&outputFormat.value==='pptx'&&r.size==null&&!r.vertical&&r.text===correction.text&&
           r.rect.join(',')===correction.rect&&t.finalPt===correction.base){
          t.finalPt=Math.min(t.cap,correction.pt);
          if(t.finalPt<t.autoPt)t.spacing=undefined;
          t.box={...t.box,x:t.box.x+correction.dx,y:t.box.y+correction.dy};
          t.reviewed=true;t.normalized=false;
        }
        const f=fields.get(r);
        r.richRefresh?.();
        if(f){
          f.pt.placeholder=String(t.reviewed||t.normalized?t.finalPt:t.autoPt);
          f.status.textContent=(t.role==='title'?'見出し':'本文')+' '+t.finalPt+' pt'+(t.normalized?'・本文統一':t.reviewed?'・AI調整':r.size!=null?'・指定':(t.measured?'・実測':'')+(t.family?'・'+t.family:t.common?'・統一':'')+(t.spacing?'・字間調整':'')+(t.limited?'・枠優先':''));
        }
      }
      summary.textContent='文字サイズ　'+records.filter(t=>t.measured).length+'件再測定・'+groups+'組統一';
      note.textContent=!valid?'下限は1〜400 ptで指定してください。現在は下限なしです。':limited?limited+'件は枠に合わせて縮小しました。大きくするには「範囲」で枠を広げてください。':'';
    }
    return {panel,row,compute,proof,uniform,uniformPanel,onUniform:fn=>{changed=fn;},info:r=>results.get(r),size:r=>results.get(r)?.finalPt??r.size??fit(r),box:r=>results.get(r)?.box??coords(r),rect:r=>r.kind==='text'?results.get(r)?.rect??r.rect:r.rect};
  }

  function fit(r){
    if(r.vertical)return verticalSize(r,coords(r));
    measure.font=(r.bold?'bold ':'')+'100px "'+font+'","Noto Sans CJK JP",sans-serif';
    const lines=r.text.split(/\r\n?|\n/),{w,h}=coords(r);
    let widest=1;for(const s of lines)widest=Math.max(widest,measure.measureText(s).width);
    const glyphs=r.colors.inkHeight*scale;
    const natural=lines.length===1&&glyphs>4&&!r.colors.complex?glyphs*(/[ぁ-鿿]/.test(r.text)?1.1:1.3):Infinity;
    return Math.max(1,Math.min(400,Math.floor(7.5*Math.min(natural,h/(1.22*lines.length),w*96/widest))/10));
  }
  function emptyOverlay(r){
    if(r.style!=='[visual] emptyRegion')return false;
    const [x,y,w,h]=r.bbox;
    return state.regions.some(t=>{
      if(t===r||t.style==='[visual] emptyRegion')return false;
      const [a,b,c,d]=t.bbox;
      return (t.gridRow||t.observed_text.trim()||/^\[visual\]/i.test(t.style))&&
        a+c/2>=x&&a+c/2<=x+w&&b+d/2>=y&&b+d/2<=y+h;
    });
  }
  function createItems(previous){
    const g=ctx(source);
    // Some models put the label and its surrounding shape in a single row.
    // Only skip the synthetic label for an exact text match inside that shape.
    // Accept a single known shape tag after the text colour. The answer
    // stays unchanged, including the IDs used for re-reading and corrections.
    const regions=state.regions.map(r=>{
      if(r.gridRow||r.active||!r.observed_text.trim()||!state.bound||state.analysisReuse||
         /^\s*\[/.test(r.style)||!r.style.includes('['))return r;
      const match=r.style.match(/^([^\[\]]+)\[shape[: ]+([a-z0-9]+)\]([^\[\]]*)$/i);
      if(!match||!Object.keys(shapeTypes).some(k=>k.toLowerCase()===match[2].toLowerCase()))return r;
      const ink=match[1].match(/^\s*(#[0-9a-f]{6})\b/i)?.[1];
      if(!ink||!/\bfill\s*=\s*(?:none|#[0-9a-f]{6})\b/i.test(r.style))return r;
      const style='[shape:'+match[2]+'] '+match[1].trim().slice(7)+' '+match[3]+' textColor='+ink;
      return {...r,style};
    });
    const ids=new Set(regions.map(r=>r.id)),labels=[];
    for(const r of regions){
      const shape=r.style.match(/^\[shape[: ]+([a-z0-9]+)\]/i)?.[1];
      if(!shape||!Object.keys(shapeTypes).some(k=>k.toLowerCase()===shape.toLowerCase())||!r.observed_text.trim()||r.active||r.gridRow)continue;
      const [x,y,w,h]=r.bbox;
      if(regions.some(t=>t!==r&&!t.gridRow&&!/^\[(shape|visual)/i.test(t.style)&&t.observed_text.trim()===r.observed_text.trim()&&contains({rect:r.bbox},{rect:t.bbox})))continue;
      let id='Caption'+(labels.length+1);while(ids.has(id))id+='x';ids.add(id);
      const color=r.style.match(/\b(?:textColor|ink)=(#[0-9a-f]{6})/i)?.[1];
      const style=(color||'')+' '+(r.style.includes('太字')?'太字 ':'')+'中央 '+(r.style.match(/fontPx=\d+/i)?.[0]||'');
      labels.push({...r,id,style,bbox:[x+.1*w,y+.25*h,.8*w,.5*h]});
    }
    return grid.importRows(mergeEmphasis([...regions,...labels].filter(r=>!r.gridRow&&!emptyOverlay(r)).map(r=>{
      const [a,b,w,h]=box(r.bbox,state.image),x=Math.floor(a),y=Math.floor(b);
      const rect=[x,y,Math.ceil(a+w)-x,Math.ceil(b+h)-y],colors=sample(g,rect);
      const kind=r.active&&r.action==='delete'?'erase':/^\[visual\]/i.test(r.style)?'image':'text';
      const text=r.active&&r.action==='replace'?r.replacement_text:r.observed_text;
      const item={id:r.id,kind,rect,recognized:r.source!=='manual',text,colors,ink:r.style.match(/#[0-9a-fA-F]{6}\b/)?.[0]||colors.ink,
        bold:/太字|\bbold\b/i.test(r.style),align:/中央|center/i.test(r.style)?'center':/右寄|right/i.test(r.style)?'right':'left',
        uncertain:r.status!=='legible'||(r.confidence!=null&&r.confidence<.8),instruction:r.active&&r.action==='instruction'&&r.instruction.trim(),size:null};
      if(kind==='text'&&state.bound&&!state.analysisReuse&&!r.active&&!r.gridRow&&
         /^\s*#[a-f0-9]{6}\b/i.test(r.style)&&!r.style.includes('[')){
        const fill=r.style.match(/\bfill\s*=\s*(#[0-9a-f]{6})\b/i)?.[1];
        // A declared text-box fill must be supported by the source, and
        // must never cover a neighbouring label or a second text box.
        if(fill&&colors.strong&&distance(rgbParts(fill),rgbParts(colors.fill))<70&&
           !regions.some(t=>t!==r&&!t.gridRow&&t.observed_text.trim()&&intersection(t.bbox,rect)))
          item.boxFill=fill;
      }
      item.vertical=/(?:縦書(?:き)?|縦組(?:み)?|\b(?:eaVert|vertical(?:-rl)?)\b)/i.test(r.style)&&!/(?:横書|横組|\bvertical-align\b)/i.test(r.style);
      if(item.vertical)item.align=/中央|center/i.test(r.style)?'center':/下寄|bottom/i.test(r.style)?'right':'left';
      if(labels.includes(r)&&!r.style.includes('#')){
        const bg=colors.bg||'#FFFFFF';item.ink=(parseInt(bg.slice(1,3),16)*.3+parseInt(bg.slice(3,5),16)*.59+parseInt(bg.slice(5,7),16)*.11)<135?'#ffffff':'#17273b';
      }
      item.sizeGroup=r.style.match(/(?:^|[\s,;])sizeGroup\s*=\s*([A-Za-z0-9_-]{1,16})(?=$|[\s,;])/i)?.[1]||'';
      item.readText=r.observed_text;item.initialInk=item.ink;
      item.hintPx=Number(r.style.match(/\bfontPx\s*=\s*(\d{1,4}(?:\.\d+)?)\b/i)?.[1]||0);
      initStyle(item,r.style);
      item.text=item.text.replace(/\r\n?/g,'\n');
      item.replaced=r.active&&r.action==='replace';
      item.emphasis=!!r.emphasis?.length;applyEmphasis(item,item.replaced?null:r.emphasis);if(!item.replaced&&r.rich)loadRich(item,r.rich);
      item.sourceInks=(item.spans||[]).map(s=>s[2]);
      const old=previous.get(item.id);
      item.origin=JSON.stringify([r.observed_text,r.action,r.active,r.replacement_text,r.style,r.emphasis,r.rich]);
      item.reused=!!old&&item.origin===old.origin;
      if(item.reused)for(const key of ['paras','fs','ff','richOff','kind','text','ink','size','fontRole','vertical','bold','align','preset','flipH','flipV','fill','line','outline','weight','transparent','under','manualInk','radius','radiusSource','dash','frame','layer','keepPixels','boxFill','spans','markers','gradient','fillTo','paintEdited','markEdited','originalInk','originalSpans','noMerge','fromPixels'])item[key]=old[key];
      if(old?.initialRect&&item.origin===old.origin&&old.initialRect.every((n,i)=>n===item.rect[i]))resizeBox(item,old.sx,old.sy);
      if(item.reused&&old.cropStart&&old.cropStart.every((n,i)=>n===item.rect[i])){
        item.cropStart=old.cropStart.slice();item.initialRect=old.initialRect.slice();resizeBox(item,old.sx,old.sy);
      }
      return item;
    })));
  }
  function uniformColour(c){
    // Exact comparison, strip by strip. Never remove details by assuming an
    // approximately uniform slide is blank.
    const g=ctx(c),first=g.getImageData(0,0,1,1).data;
    for(let y=0;y<c.height;y+=64){
      const data=g.getImageData(0,y,c.width,Math.min(64,c.height-y)).data;
      for(let j=0;j<data.length;j+=4)if(data[j]!==first[0]||data[j+1]!==first[1]||data[j+2]!==first[2]||data[j+3]!==255)return null;
    }
    return hex(Array.from(first.slice(0,3)));
  }
  function asPicture(r){return !simpleBox(r)&&!grid.owns(r)&&(r.kind==='image'||r.kind==='keep'&&(rebuild()||!!enclosing(items,r)));}
  function shapeList(){
    const list=items.filter(r=>r.kind==='shape'&&!grid.owns(r));
    if(compatEnabled())for(const item of items)if(simpleBox(item))list.push(boxForUnknown(item));
    return list.sort((a,b)=>area(b)-area(a));
  }
  // The canvas is drawn in shape, picture, text order. Pick the topmost visible part.
  function partAtPoint(x,y){
    const boxes=shapeList();
    const pictures=items.filter(asPicture);
    const text=items.filter(r=>r.kind==='text'&&!grid.owns(r));
    const visible=[...boxes.filter(r=>!isFrame(r)&&!frontBubbles.has(r)),...pictures,...frontBubbles,...(sourceToggle.value==='1'?[]:text),...boxes.filter(isFrame)];
    for(let i=visible.length-1;i>=0;i--){
      const part=visible[i];
      const box=part.kind==='text'?typography.box(part):coords(part);
      if(x>=box.x&&x<=box.x+box.w&&y>=box.y&&y<=box.y+box.h){if(isFrame(part)&&Math.min(x-box.x,box.x+box.w-x,y-box.y,box.y+box.h-y)>Math.max(4,part.weight))continue;return part.fallbackOwner||part;}
    }
    return null;
  }
  function refresh(proofShot=false){
    notice.textContent='';
    if(!source)return;
    cropping.update();
    const g=ctx(view),s=ctx(base);
    const white=rebuild();
    if(white){s.fillStyle='#ffffff';s.fillRect(0,0,base.width,base.height);}
    else s.drawImage(clean||source,0,0);
    warnings=[];
    grid.syncFormat();
    grid.compare.hidden=!sheetMode()||!grid.count;
    grid.prepareBars(shapeList());
    const textItems=items.filter(r=>r.kind==='text'&&!grid.owns(r));
    typography.compute(textItems);
    const images=items.filter(asPicture);
    findBubbles(images,textItems);
    patchCaptions(images,textItems);
    for(const r of items){
      const controls=captionControls.get(r);
      if(!controls)continue;
      const {node,colour,use}=controls;
      use.checked=!!captionFill(r);
      if(use.checked)colour.value=captionFill(r);
      node.hidden=outputFormat.value!=='pptx'||r.kind!=='text'||(!r.boxFill&&!images.some(pic=>intersection(pic.rect,r.rect)));
    }
    cropping.summary.textContent=patches.length?'補正 '+patches.length+'か所（'+[...new Set(patches.map(p=>p.t.id))].join('、')+'）。図版の端は透明化または背景色で補い、編集可能な文字を残します。補正を外すと元の画素に戻ります。':'各図版の「切り抜きの四辺を調整」で表示枠を変えられます。';
    if(captionBackings.size)cropping.summary.textContent+=' 白文字の背景を補った文字枠 '+captionBackings.size+' 件。';
    if(autoTrims.size)cropping.summary.textContent+=' 白い余白で自動トリミング '+autoTrims.size+' 件。';
    if(frontBubbles.size)cropping.summary.textContent+=' 付箋・吹き出し '+frontBubbles.size+'件を図版の手前に配置。';
    if(overlayCuts.length)cropping.summary.textContent+=' 図版の重なり '+overlayCuts.length+'か所を部分的に透明化。隠れた絵は復元できません。補正を外すと元に戻ります。';
    if(!state.bound&&state.regions.some(r=>r.source!=='manual'))warnings.push('読取結果と元画像の一致を確認してください。');
    if(state.analysisReuse)warnings.push('前の画像の座標を利用中です。');
    if(!white&&clean)warnings.push('差し替えた背景と図版の位置を確認してください。');
    for(const r of items){
      if(r.kind==='keep'||grid.owns(r))continue;
      if(r.kind==='text'){
        if(r.ambiguous&&!r.fromPixels)warnings.push(r.id+' の全文が複数色で返されました。色を確認');
        if(r.missed)warnings.push(r.id+' の部分色の対象語を確認');
        if(textInk(r)!==r.ink)warnings.push(r.id+' の淡い文字を濃色に調整。文字色の指定で変更可');
        if(!r.text.trim()||r.text.includes('□')||r.uncertain)warnings.push(r.id+' の表記を確認');
        if(r.instruction)warnings.push(r.id+' の自由記述指示は未適用');
        if(r.size!=null&&r.size>typography.info(r).cap)warnings.push(r.id+' が枠からはみ出す可能性あり');
        if(typography.size(r)<7)warnings.push(r.id+' は7pt未満');
      }
    }
    const figures=shapeList();
    compatSummary(figures);
    // Erase the old pixels once at the outermost boundary. Never burn the
    // fill of a child text box into the slide under a movable group.
    if(!white)for(const r of [...items.filter(r=>r.kind!=='shape'),...figures]){
      if(isFrame(r)||grid.owns(r)||r.kind==='keep'||enclosing(figures,r))continue;
      if(!clean||r.kind==='image'||r.kind==='shape'||r.under){
        const [x,y,w,h]=typography.rect(r);
        const pad=r.kind==='shape'&&r.outline?Math.min(8,Math.ceil(r.weight/(2*scale))):0;
        s.fillStyle=underColour(r);s.fillRect(x-pad,y-pad,w+2*pad,h+2*pad);
        if(r.colors.complex&&!r.under)warnings.push(r.id+' の背景の補完色を確認');
      }
    }
    for(const f of figures){
      if(!items.some(q=>q.kind!=='keep'&&q.kind!=='erase'&&contains(f,q)))warnings.push(f.id+' の中に未分離の文字・図版がないか確認');
      if(items.some(q=>q.kind==='keep'&&contains(f,q)))warnings.push(f.id+' 内の「そのまま」は元の見た目でグループに含めます');
    }
    const overlaps=(a,b)=>{const [x,y,w,h]=a.rect,[u,v,i,j]=b.rect;return x<u+i&&x+w>u&&y<v+j&&y+h>v;};
    if(!white&&typeof artwork!=='undefined')artwork.clearBase(s);
    if(!white)grid.clearBase(s);
    const active=items.filter(r=>r.kind!=='keep'&&!grid.owns(r));
    let overlap=0;
    for(let i=0;i<active.length;i++)for(let j=0;j<i;j++)if(overlaps(active[i],active[j])&&
      !patches.some(p=>(p.pic===active[i]&&p.t===active[j])||(p.pic===active[j]&&p.t===active[i]))&&
      !(active[i].kind==='shape'&&contains(active[i],active[j]))&&!(active[j].kind==='shape'&&contains(active[j],active[i]))){
      if(overlap++<5)warnings.push(active[j].id+' と '+active[i].id+' が重複');
    }
    if(overlap>5)warnings.push('ほか '+(overlap-5)+' 組が重複');
    g.clearRect(0,0,view.width,view.height);
    if(sourceToggle.value==='4')g.drawImage(pictureSource(),0,0,view.width,view.height);
    else if(['2','3'].includes(sourceToggle.value))g.drawImage(source,0,0,view.width,view.height);
    else {
      g.drawImage(base,0,0,view.width,view.height);
      for(const r of figures)if(!isFrame(r)&&!frontBubbles.has(r)&&!grid.barShapes.has(r))drawShape(g,shapeData(r));
      grid.paint(g);
      for(const r of figures)if(grid.barShapes.has(r))drawShape(g,shapeData(r));
      grid.paintBarLabels(g);
      for(const r of images){
        const rect=visiblePhoto(r),{x,y,w,h}=coords({rect}),cuts=patches.filter(p=>p.pic===r&&p.cut);
        if(cuts.length){
          g.save();g.beginPath();g.rect(x,y,w,h);
          for(const cut of cuts){const q=coords(cut);g.rect(q.x,q.y,q.w,q.h);}
          g.clip('evenodd');
        }
        if(overlayCuts.some(p=>p.pic===r)){
          const [a,b,c,d]=r.rect,tile=canvas(Math.ceil(w),Math.ceil(h)),gc=ctx(tile);
          gc.scale(tile.width/c,tile.height/d);
          gc.drawImage(pictureSource(),a,b,c,d,0,0,c,d);
          removeOverlayPixels(gc,a,b,r);
          g.drawImage(tile,x,y,w,h);tile.width=0;
        }else g.drawImage(pictureSource(),...rect,x,y,w,h);
        if(cuts.length)g.restore();
      }
      for(const p of patches){
        if(p.cut||autoTrims.has(p.pic))continue;
        const {x,y,w,h}=coords(p);
        if(p.tile)g.drawImage(p.tile,x,y,w,h);
        else {g.fillStyle=p.fill;g.fillRect(x,y,w,h);}
      }
      for(const r of frontBubbles)drawShape(g,shapeData(r));
      if(sourceToggle.value==='0')for(const r of textItems){
        const {x,y,w,h}=typography.box(r),px=typography.size(r)*4/3;
        const lines=r.text.split(/\r\n?|\n/);
        if(outputFormat.value==='pptx'&&captionFill(r)){g.fillStyle=captionFill(r);g.fillRect(x,y,w,h);}
        g.font=(r.bold?'bold ':'')+Math.max(1,px)+'px "'+font+'","Noto Sans CJK JP",sans-serif';
        g.fillStyle=textInk(r);g.textAlign=r.align;g.textBaseline='middle';
        if(r.vertical){
          drawVertical(g,r,textInk(r),{x,y,w,h},px);
          continue;
        }
        const rich=richLayout(r,textInk(r),typography.size(r));
        if(rich){if(drawParagraphs(g,rich,{x,y,w,h}))warnings.push(r.id+' の段落が枠からはみ出す可能性があります');continue;}
        const pos=r.align==='left'?x:r.align==='right'?x+w:x+w/2;
        const extra=inferred(r);
        drawRich(g,extra?{...r,...extra}:r,textInk(r),pos,y+h/2-(lines.length-1)*px*.6,px*1.2,typography.info(r).spacing?w*.98:Infinity);
      }
    }
    if(['0','1'].includes(sourceToggle.value))for(const r of figures)if(isFrame(r))drawShape(g,shapeData(r));
    if(sourceToggle.value==='0'&&typeof artwork!=='undefined')artwork.overlay(g);
    if(proofShot!==true){sizing.draw(g);cropping.draw(g);grid.overlay(g);}
    effectPanel.hidden=!items.length;
    const gradients=figures.filter(r=>inferred(r)?.gradient).length;
    const marked=textItems.reduce((n,r)=>n+(inferred(r)?.markers?.length||0),0);
    effectInfo.textContent=localPaint.checked?'　推定で追加したグラデーション '+gradients+' 件、蛍光ペン '+marked+' か所':'';
    const notes=figures.filter(r=>tableNote(r)&&isFrame(r)&&!r.transparent);
    if(notes.length)warnings.unshift('表上の注記 '+notes.map(r=>r.id).join('、')+' は枠だけを最前面に配置');

    const combined=items.reduce((n,r)=>n+(r.combined||0),0);
    report.textContent=(ungroup.checked?'グループ化せずに保存。標準表のセルは維持します。\n':'')+(combined?'色付きの重複 '+combined+' 件を文中に統合しました。\n':'')+`文字 ${textItems.length} 個　図版 ${images.length} 個　図形 ${figures.length} 個　表 ${grid.count} 件　確認事項 ${warnings.length} 件\n`+(white?'白紙に配置します。未認識の部分は「元画像」で確認してください。\n':'')+warnings.join(' ／ ');
  }

  async function snapshot(mode='both'){
    if(mode==='pptx'&&sheetMode())return {tables:grid.sheetTables(),texts:[]};
    refresh();
    need(source&&(items.length||grid.count),'元画像を開き、読取または範囲の追加をしてください。');
    need(height>=96&&height<=5376,'この縦横比には対応していません。画像を分割してお試しください。');
    const figures=shapeList().map(shapeData),texts=grid.barLabels.slice(),pics=items.filter(asPicture);
    for(const r of items)if(r.kind==='text'&&!grid.owns(r)){
      need(r.text.trim(),r.id+' の文字を入力するか、種類を変更してください。');
      need(r.text!=='□',r.id+' の「□」を実際の文字に直すか、図版の場合は「画像として分離」にしてください。');
      const size=typography.size(r);
      need(Number.isFinite(size)&&size>=1&&size<=400,r.id+' の文字サイズを1〜400ptにしてください。');
      texts.push({...(outputFormat.value==='pptx'&&captionFill(r)?{boxFill:captionFill(r)}:{}),rich:richLayout(r,textInk(r),size),name:r.id,parent:typography.info(r).band?.id||enclosing(items.filter(a=>!grid.owns(a)),r)?.id,text:r.text,...verticalFrame(r,size),...typography.box(r),spacing:typography.info(r).spacing,size,typeface:font,color:textInk(r),...(r.markers?.length?{markers:r.markers.map(x=>x.slice())}:{}),...inferred(r),...(r.spans?.length?{spans:r.spans.map(x=>x.slice())}:{}),bold:r.bold,align:r.align,valign:'mid',autoFit:'shrink'});
    }
    need(texts.length||pics.length||figures.length||grid.count||(typeof artwork!=='undefined'&&artwork.count),'文字・図版・図形を1件以上指定してください。');
    const white=rebuild(),solid=white?'#ffffff':figures.length?uniformColour(base):null;
    const assets=[{solid,name:'背景',file:'background.png',x:0,y:0,w:960,h:height,bytes:solid?null:await png(base)}];
    const keep=cropping.percent(),wantLayers=mode!=='pptx'&&typeof bundle==='function';
    const layerPics=[];
    let original;
    for(const r of pics){
      const info={name:r.id,parent:enclosing(items.filter(a=>!grid.owns(a)),r)?.id,file:'object-'+assets.length+'.png',...coords({rect:visiblePhoto(r)})};
      for(const p of patches)if(p.pic===r){
        const txt=texts.find(q=>q.name===p.t.id);
        if(p.cut)continue;
        if(p.edge||p.seam){
          if(txt&&txt.parent&&!info.parent)delete txt.parent;
        }else if(txt&&txt.parent===info.parent)txt.parent=info.name;
      }
      const exactUnknown=compatEnabled()&&r.unknownTag;
      const {rect,crop}=pictureWindow(r,exactUnknown?0:keep);
      const share=!exactUnknown&&r.kind==='image'&&keep==='full'&&mode!=='layers';
      const exact=wantLayers||(!share&&!crop)?await pictureBytes(visiblePhoto(r)):null;
      if(wantLayers)layerPics.push({...info,bytes:exact});
      if(share){
        // Use the same source as the preview, including a user-supplied clean layer.
        if(!original)original=await fullPicture();
        assets.push({...info,file:'original.png',bytes:original,crop});
      }else if(mode!=='layers'&&crop){
        assets.push({...info,bytes:await pictureBytes(rect),crop});
      }else assets.push({...info,bytes:exact});
    }
    // Export backing pixels separately from editable figures. Crop each picture to its frame.
    const tables=await grid.collect(assets,wantLayers?layerPics:null);
    if(typeof artwork!=='undefined')await artwork.collect(assets);
    const layerAssets=wantLayers?[{...assets[0],bytes:assets[0].bytes||await png(base)},...layerPics]:undefined;
    return {height,assets,layerAssets,texts,figures,tables,compat:compatEnabled(),...(mode==='both'?{sheetTables:grid.sheetTables()}:{}),grouped:!ungroup.checked,compactLabels:!ungroup.checked&&compactLabels.checked,name:state.image.name};
  }
  // Optional final-stage artwork. No AI roundtrip or changes to the source map.
  // Boxes use original integer pixels. Only fully contained parts are replaced.
  function artworkEditor(){
    let locks=[],original=null,read=null,edit=-1,draft=null,anchor=null;
    const owned=grid.owns;
    const available=()=>outputFormat.value==='pptx'&&source&&original===source&&read===state.regions;
    const active=()=>available()?locks:[];
    const covers=([x,y,w,h],[a,b,u,v])=>x<=a&&y<=b&&x+w>=a+u&&y+h>=b+v;
    grid.owns=r=>owned(r)||(locks.length>0&&available()&&locks.some(rect=>covers(rect,r.rect)));
    const labels=()=>items.filter(r=>r.kind==='text'&&r.text.trim()&&!owned(r));
    // Small corner intrusions from neighbouring captions are punched out
    // of the PNG. Never clip inside a selected word. A true cut blocks apply.
    function edges(rect){
      const keep=[],cut=[],inside=labels().filter(r=>covers(rect,r.rect));
      for(const q of labels()){
        if(covers(rect,q.rect))continue;
        const a=intersection(rect,q.rect);
        if(!a)continue;
        const [, ,u,v]=q.rect;
        if(inside.length&&a[2]*a[3]<=u*v*.18&&a[2]<rect[2]*.16&&a[3]<rect[3]*.22&&
           !inside.some(r=>intersection(r.rect,a)))keep.push(a);
        else cut.push(q);
      }
      return {keep,cut};
    }
    const partial=()=>draft?edges(draft).cut:[];
    function raster(rect,c){
      const [x,y,w,h]=rect,g=ctx(c);
      g.clearRect(0,0,c.width,c.height);g.drawImage(source,x,y,w,h,0,0,c.width,c.height);
      for(const [a,b,u,v] of edges(rect).keep)g.clearRect((a-x)*c.width/w,(b-y)*c.height/h,u*c.width/w,v*c.height/h);
      return c;
    }
    const other=rect=>locks.some((q,i)=>i!==edit&&intersection(rect,q));
    function invalid(rect){
      if(!rect||rect[2]<4||rect[3]<4)return '4px以上の範囲を囲んでください。';
      if(other(rect))return '登録済みの範囲と重なります。範囲を分けて指定してください。';
      if(grid.overlaps(rect))return '表に重なっています。セルを避けて選択してください。';
      return '';
    }
    const under=new WeakMap();
    function clearBase(g){
      for(const rect of active()){
        if(!under.has(rect))under.set(rect,sample(ctx(source),rect).outer||'#ffffff');
        g.fillStyle=under.get(rect);g.fillRect(...rect);
      }
    }
    function overlay(g){
      for(const rect of active()){
        const b=coords({rect});g.drawImage(raster(rect,canvas(Math.max(1,Math.round(b.w)),Math.max(1,Math.round(b.h)))),b.x,b.y,b.w,b.h);
      }
    }
    async function collect(assets){
      for(const [i,rect] of active().entries()){
        if(grid.overlaps(rect)||edges(rect).cut.length)
          throw Error('原画 '+(i+1)+' に表や文字がかかっています。原画の指定範囲を調整してください。');
        const c=raster(rect,canvas(rect[2],rect[3]));
        assets.push({...coords({rect}),name:'原画 '+(i+1),file:'artwork-'+(i+1)+'.png',bytes:await png(c),artwork:true});
      }
    }
    return {set(rects){
      original=source;read=state.regions;
      for(const rect of rects){
        need(Array.isArray(rect)&&rect.length===4&&rect.every(Number.isInteger)&&rect[0]>=0&&rect[1]>=0&&rect[0]+rect[2]<=source.width&&rect[1]+rect[3]<=source.height,'Invalid artwork rectangle');
        need(!invalid(rect),invalid(rect));
        locks.push(rect.slice());
      }
    },overlay,collect,clearBase,intersects:rect=>active().some(q=>intersection(q,rect)),get count(){return active().length;}};
  }
  const {toggle:compatToggle,info:compatInfo,panel:compatPanel}=shapeCompatibility(paint);
  const typography=fontPanel(paint),sizing=sizePanel(paint),cropping=cropPanel(paint);
  const grid=tableEditor(view,paint);
  const artwork=artworkEditor();
  const target=options.format||'pptx';
  outputFormat.value=target==='docx'?(options.fixed?'fixed':'flow'):target==='xlsx'&&options.textOnly?'xlsxText':target;
  const g=ctx(source);
  g.fillStyle='white';g.fillRect(0,0,image.width,image.height);g.drawImage(bitmap,0,0);
  backgroundMode.value='white';
  cropping.select.value=String(options.margin??0);
  cropping.correct.checked=options.cleanCaptions!==false;
  ungroup.checked=options.group===false;
  compactLabels.checked=!!options.compactLabels;
  localPaint.checked=!!options.localPaint;
  typography.uniform.checked=!!options.uniform;
  compatToggle.checked=!!options.compat;
  items=createItems(new Map());
  sizing.rebuildList(true);
  if(options.cards)detectCards();
  if(options.frames)detectDashedFrames();
  if(options.detectTable==='lines')grid.auto();
  if(options.detectTable==='text')grid.fromWords();
  if(options.artwork?.length){
    need(target==='pptx','Artwork regions require PPTX');
    artwork.set(options.artwork);
  }
  refresh();
  const page=await snapshot('pptx');
  if(target==='csv')need(page.tables.length===1,'CSV requires one table. Use XLSX for multiple tables.');
  const result=await writeDeck([page],'output');
  return {blob:result.blob,warnings:warnings.slice(),preview:view,summary:{
    texts:page.texts.length,shapes:page.figures?.length||0,visuals:page.assets?.filter(a=>a.file!=='background.png').length||0,tables:page.tables.length}};
};
});
