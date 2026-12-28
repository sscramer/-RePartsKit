// SPDX-License-Identifier: MIT
(function(root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory(require('./office.js'),require('./reader.js'),require('./layout.js'));
  else root.RePartsKit = factory(root.RePartsOffice,root.RePartsReader,root.RePartsLayout);
})(globalThis, function(createWriters,createReader,layout) {
  'use strict';
  const {presets,dashes} = createWriters();
  const formats = ['pptx','docx','xlsx','csv'];
  const check = (ok,msg) => { if(!ok) throw new Error(msg); };
  const list = (value,max,label) => {
    check(Array.isArray(value) && value.length<=max, 'Invalid or oversized '+label);
    return value;
  };
  const between = (n,lo,hi) => Number.isFinite(n) && n>=lo && n<=hi;
  const str = (s,max=32767) => {
    check(typeof s==='string' && s.length<=max && !/[\uD800-\uDFFF]/u.test(s),'Invalid or oversized text');
    return s.replace(/\r\n?/g,'\n');
  };
  function dimensions(image) {
    const {width:w,height:h}=image||{};
    check(Number.isInteger(w)&&Number.isInteger(h)&&between(w,1,32768)&&between(h,1,32768)&&w*h<=4e7,'Invalid image dimensions (40 MP maximum)');
    if(image.sha256!=null)check(/^[a-f0-9]{64}$/i.test(image.sha256),'Invalid image digest');
    return {width:w,height:h,...(image.sha256?{sha256:image.sha256.toLowerCase()}:{})};
  }
  function parse(input) {
    if(typeof input==='string'){
      check(input.length<=4e6,'Map exceeds 4M characters');
      input=createReader().parseJSON(input);
    }
    check(input?.kind==='image-text-map' && input.version===1,'Expected image-text-map version 1');
    const image=dimensions(input.image);
    const {part=1,more=false}=input;
    check(Number.isInteger(part)&&between(part,1,128)&&typeof more==='boolean','Invalid part or more');
    const regions=list(input.regions??[],2000,'regions'),tables=list(input.tables??[],64,'tables');
    check(regions.length+tables.length>0,'Empty response');
    return {kind:input.kind,version:1,image,part,more,regions,tables};
  }
  // Parts describe one page. No global replacement by matching string.
  function combine(parts) {
    check(list(parts,128,'parts').length,'No parts');
    let result;
    parts.map(parse).forEach((p,i)=>{
      if(!result) result={...p,regions:[],tables:[]};
      check(p.part===i+1 && (!i||result.more),'Unexpected part '+p.part);
      check(JSON.stringify(p.image)===JSON.stringify(result.image),'Different image between parts');
      result.regions.push(...p.regions);
      result.tables.push(...p.tables);
      result.more=p.more;
    });
    return parse(result);
  }
  function prompt(image,options={}) {
    const {format='pptx',part=1,prior=[],origin=''}=options;
    check(formats.includes(format)&&Number.isInteger(part)&&between(part,1,128),'Invalid format or part');
    const rows=prior.length?prepare({...combine(prior),more:false},options).regions:[];
    return createReader(options).prompt(dimensions(image),part,rows,origin);
  }
  // Accept the compact v1 map as well as point-based offsets used by earlier clients.
  function prepare(input,options){
    const map=Array.isArray(input)?combine(input):parse(input);
    check(!map.more&&map.part===1,'Incomplete map');
    check(formats.includes(options.format||'pptx'),'Invalid format');
    const px=pt=>pt*map.image.width/720;
    const tables=map.tables.map((t,i)=>({...t,id:t.id??'T'+(i+1),
      cells:t.cells.map(row=>row.map(c=>c&&typeof c==='object'?str(c.text):c))}));
    const rows=map.regions.map(r=>{
      if(!Array.isArray(r)||typeof r[5]!=='string')return r;
      const a=r.slice(),extra=r[6];
      a[5]=a[5].replace(/\b(?:fontSize|size)=(?=\d)/ig,'fontPx=');
      if(extra?.lines||extra?.spans){
        a[6]=ranges(extra.spans,r[4]).map(([l,h,c,b])=>{
          const word=r[4].slice(l,h);
          return [word,c,r[4].slice(0,l).split(word).length,b];
        });
        if(extra.lines)a[7]={p:list(extra.lines,128,'lines').map(v=>[px(v.size||0),v.align,100,v.bold])};
      }
      return a;
    });
    const reader=createReader(options);
    const regions=reader.decode({...map,tables,regions:rows});
    // Only apply explicit cell styles at the matching table and row.
    for(const r of regions)if(r.gridRow){
      const g=r.gridRow,i=tables.findIndex(t=>t.id===g.id&&(t.start??0)<=g.start&&g.start<(t.start??0)+t.cells.length);
      if(i<0)continue;
      const row=map.tables[i].cells[g.start-(tables[i].start??0)];
      if(row.some(c=>c&&typeof c==='object'))g.overrides=row.map(c=>{
        if(!c||typeof c!=='object')return {};
        const o={};
        if(c.align){check(['left','center','right'].includes(c.align),'Invalid cell alignment');o.align=c.align;o.manualAlign=true;}
        if(typeof c.bold==='boolean')o.bold=c.bold;
        for(const k of ['ink','fill'])if(c[k])o[k]=color(c[k],null)||'#FFFFFF';
        if(between(c.size,1,400))o.size=c.size;
        if(c.spans)o.spans=ranges(c.spans,c.text);
        return o;
      });
    }
    return {map,regions};
  }
  async function rasterize(input,expected){
    check(input instanceof Uint8Array||input instanceof Blob,'Pass source image bytes or a Blob');
    check((input.size??input.byteLength)<=64*1024*1024,'Image exceeds 64 MB');
    const b=input instanceof Blob?new Uint8Array(await input.arrayBuffer()):input;
    const magic=(i,s)=>[...s].every((ch,j)=>b[i+j]===ch.charCodeAt());
    const type=magic(0,'\x89PNG\r\n\x1a\n')?'image/png':magic(0,'\xff\xd8\xff')?'image/jpeg':
      magic(0,'RIFF')&&magic(8,'WEBP')?'image/webp':'';
    check(type,'Expected PNG, JPEG or WebP');
    const sha256=Array.from(new Uint8Array(await crypto.subtle.digest('SHA-256',b)),v=>v.toString(16).padStart(2,'0')).join('');
    check(!expected?.sha256||sha256===expected.sha256,'Source image does not match the map');
    let bitmap,canvas;
    if(typeof document==='object'){
      canvas=(width,height)=>Object.assign(document.createElement('canvas'),{width,height});
      bitmap=new Image();
      bitmap.src=URL.createObjectURL(new Blob([b],{type}));
      try{await bitmap.decode();}finally{URL.revokeObjectURL(bitmap.src);}
    }else{
      let backend;
      try{backend=require('@napi-rs/canvas');}catch{throw Error('Image analysis needs @napi-rs/canvas. Run npm install --ignore-scripts in the package directory.');}
      canvas=backend.createCanvas;
      bitmap=await backend.loadImage(Buffer.from(b));
    }
    const image=dimensions({width:bitmap.naturalWidth||bitmap.width,height:bitmap.naturalHeight||bitmap.height,sha256});
    check(!expected||image.width===expected.width&&image.height===expected.height,'Source image does not match the map');
    return {image,canvas,bitmap};
  }
  async function imageInfo(bytes){return (await rasterize(bytes)).image;}
  async function render(input,options={}){
    const {map,regions}=prepare(input,options);
    if(options.artwork)list(options.artwork,128,'artwork');
    check(['0','15','30','50','100','full'].includes(String(options.margin??0)),'Invalid crop margin');
    check(!options.detectTable||['lines','text'].includes(options.detectTable),'Invalid table detection mode');
    return layout(map.image,regions,options,await rasterize(options.image,map.image));
  }
  function color(c,fallback) {
    if(c==null)return fallback;
    if(c==='none')return null;
    check(typeof c==='string'&&/^#[a-f\d]{6}$/i.test(c),'Invalid RGB color');
    return c;
  }
  function style(s) {
    str(s,1024);
    const get=k=>s.match(new RegExp('\\b'+k+'=([^\\s;]+)','i'))?.[1];
    const size=Number(get('size')||get('fontSize')||0);
    check(between(size,0,32768),'Invalid font size');
    return {ink:color(s.match(/#[a-f\d]{6}/i)?.[0],null),
      bold:/\bbold\b|太字/i.test(s),align:/center|中央/i.test(s)?'center':/right|右寄/i.test(s)?'right':'left',
      vertical:/\bvertical\b|縦書/i.test(s),size,get};
  }
  function makeMeasure() {
    if(typeof document!=='undefined')return document.createElement('canvas').getContext('2d');
    return {font:'100px',measureText(text){
      const px=Number(this.font.match(/([\d.]+)px/)?.[1]||100);
      let em=0;
      for(const ch of text)em+=ch.codePointAt(0)>255?1:/[MW@%]/.test(ch)?.91:/[il .]/.test(ch)?.32:.6;
      return {width:px*em};
    }};
  }
  function ranges(raw,text){
    let end=0;
    return list(raw??[],256,'spans').map(entry=>{
      const [a,b,ink,bold]=list(entry,4,'span');
      check(Number.isInteger(a)&&Number.isInteger(b)&&a>=end&&b>a&&b<=text.length,'Invalid span');
      check(!/[\uDC00-\uDFFF]/.test(text[a])&&!/[\uDC00-\uDFFF]/.test(text[b]),'Split Unicode character');
      end=b;
      return [a,b,color(ink,null)||'#162836',bold===true];
    });
  }
  function model(input,options={}) {
    const map=Array.isArray(input)?combine(input):parse(input);
    check(!map.more && map.part===1,'Incomplete response. Supply all parts in order.');
    const {width,height}=map.image;
    const scale=960/width, h=height*scale;
    const fmt=options.format??'pptx';
    check(formats.includes(fmt),'Unknown output format');
    const sheet=fmt==='xlsx'||fmt==='csv';
    if(!sheet)check(between(h,96,5376),'Unsupported page aspect ratio');
    const measure=makeMeasure(),face='Yu Gothic',writer=createWriters(measure,face);
    const page={height:h,grouped:options.group!==false,assets:[],figures:[],texts:[],tables:[]};
    const crops=[],cellBoxes=[];
    let cellCount=0,chars=0;
    function read(s) {
      const text=str(s);
      chars+=text.length;
      check(chars<=1e6,'Too much text');
      return text;
    }
    function edges(seq,max,limit){
      list(seq,limit,'table boundaries');
      check(seq.length>=2 && seq.every((v,i)=>between(v,0,max)&&(!i||v-seq[i-1]>=0.1)),'Invalid table boundaries');
      return seq.map(n=>n*scale);
    }
    for(const [i,t] of map.tables.entries()){
      const x=edges(t.x,width,257),y=edges(t.y,height,2001);
      const n=x.length-1,m=y.length-1;
      cellCount+=n*m;
      check(cellCount<=25000 && list(t.cells,m,'rows').length===m,'Invalid table height or too many cells');
      const header=t.header??0;
      check(Number.isInteger(header)&&between(header,0,m),'Invalid header');
      const merge=list(t.merge??[],n*m,'merges');
      for(const span of merge)check(list(span,4,'merge').length===4&&span.every(Number.isInteger),'Invalid merge');
      const cells=t.cells.map((row,r)=>{
        check(list(row,n,'cells').length===n,'Table row width mismatch');
        return row.map(value=>{
          const a=typeof value==='string'||typeof value==='number'?{text:String(value)}:value;
          const text=read(a.text),isHeader=r<header;
          const align=a.align??(isHeader?'center':'left');
          check(['left','center','right'].includes(align),'Invalid cell alignment');
          return {text,align,isHeader,manualAlign:!!a.align,valign:'middle',bold:a.bold??isHeader,
            fill:color(a.fill,isHeader?'#DEEDF9':'#FFFFFF'),ink:color(a.ink,'#142D46')||'#142D46',
            size:between(a.size,1,400)?a.size:14,spans:ranges(a.spans,text)};
        });
      });
      const line=color(t.style?.border,'#7390A7');
      const table={x,y,cells,merge,name:'Table '+(i+1),line,weight:line?1:0};
      writer.gridVisit(table,(cell,box,r,c,text,raw)=>cellBoxes.push({...box,text,raw}));
      page.tables.push(table);
    }
    if(sheet){
      check(page.tables.length,'No tables in map');
      check(fmt!=='csv'||page.tables.length===1,'CSV requires one table. Use XLSX for multiple tables.');
      return {page,writer,crops,map,fmt};
    }
    page.assets.push({name:'Background',file:'background.png',solid:'#FFFFFF',x:0,y:0,w:960,h});
    let cropPixels=0;
    for(const [i,row] of map.regions.entries()){
      const [x,y,w,rh,label,raw='',extra={}]=list(row,7,'region');
      check(between(x,0,width)&&between(y,0,height)&&between(w,0.1,width-x)&&between(rh,0.1,height-y),'Out of bounds region '+(i+1));
      const text=read(label),s=style(raw),get=s.get;
      check(extra && typeof extra==='object' && !Array.isArray(extra),'Expected region details object');
      const box={x:x*scale,y:y*scale,w:w*scale,h:rh*scale,name:'Part '+(i+1)};
      const shape=raw.match(/^\[shape:([a-z0-9]+)\]/i);
      if(shape){
        const preset=presets.find(k=>k.toLowerCase()===shape[1].toLowerCase());
        check(preset,'Unsupported shape '+shape[1]+'. Use [visual] or a supported preset.');
        check(!text,'Provide shape labels in a separate text region');
        const fill=color(get('fill'),'#DAEAF7'),line=color(get('line'),null);
        const weight=Number(get('width')??2)*scale;
        const radius=Number(get('radius')??Math.min(w,rh)/6);
        check(between(weight,0,960)&&between(radius,0,32768),'Invalid stroke or radius');
        const dash=get('dash')||'solid';
        check(dashes.includes(dash),'Invalid dash style');
        const frame=!fill&&!!line;
        const cell=preset==='rect'&&fill&&!line&&cellBoxes.find(b=>['x','y','w','h'].every(k=>Math.abs(b[k]-box[k])<1.5));
        if(cell){cell.raw.fill=fill;continue;}
        page.figures.push({...box,preset,fill,line,weight,dash,frame,onGrid:!!cellBoxes.length&&preset!=='rect',
          adj:Math.round(Math.min(.5,radius/Math.min(w,rh))*100000),flipH:/\bflipH\b/.test(raw),flipV:/\bflipV\b/.test(raw),
          gradient:['x','y'].includes(get('gradient'))?get('gradient'):null,fillTo:color(get('fillTo'),null)});
      }else if(/^\[visual\]/i.test(raw)){
        check(!text,'Use empty text for [visual]');
        const rect=[Math.floor(x),Math.floor(y),Math.ceil(x+w)-Math.floor(x),Math.ceil(y+rh)-Math.floor(y)];
        cropPixels+=rect[2]*rect[3];
        check(cropPixels<=4e7&&crops.length<256,'Too many visual pixels');
        crops.push({box,rect});
      }else{
        check(text.trim()&&!raw.startsWith('['),'Expected visible text, [visual] or [shape:...]');
        const lines=text.split('\n');
        check(lines.length<=500,'Too many text lines');
        measure.font=(s.bold?'bold ':'')+'100px "'+face+'", sans-serif';
        const length=Math.max(1,...lines.map(v=>s.vertical?Array.from(v).length:measure.measureText(v).width/100));
        const fit=Math.min((s.vertical?box.w:box.h)/(lines.length*1.22),(s.vertical?box.h:box.w)*.96/length);
        const size=Math.max(1,Math.min(400,(s.size?s.size*scale:fit)*.75));
        const item={...box,text,size,color:s.ink||'#142D46',bold:s.bold,align:s.align,vertical:s.vertical,
          typeface:face,spans:ranges(extra.spans,text)};
        if(extra.lines!=null){
          check(list(extra.lines,500,'lines').length===lines.length,'Line styles mismatch');
          item.rich=lines.map((v,j)=>{
            const a=extra.lines[j],align=a.align||s.align;
            check(['left','center','right'].includes(align),'Invalid alignment');
            const ink=color(a.ink,item.color)||item.color;
            const n=between(a.size,1,400)?a.size:size;
            const start=lines.slice(0,j).join('\n').length+(j?1:0),runs=[];
            let off=0;
            function add(end,c,b){if(end>off)runs.push({text:v.slice(off,end),face,size:n,ink:c,bold:!!b});off=end;}
            for(const [l,u,c,b] of item.spans)if(u>start&&l<start+v.length){
              add(Math.max(0,l-start),ink,a.bold??item.bold);add(Math.min(v.length,u-start),c,b||a.bold||item.bold);
            }
            add(v.length,ink,a.bold??item.bold);
            if(!runs.length)runs.push({text:'',face,size:n,ink,bold:false});
            return {align,gap:100,runs};
          });
        }
        const match=cellBoxes.filter(b=>text===b.text&&box.x>=b.x-1&&box.y>=b.y-1&&box.x+box.w<=b.x+b.w+1&&box.y+box.h<=b.y+b.h+1);
        if(match.length===1&&!s.vertical&&!item.rich) {
          const c=match[0].raw;
          Object.assign(c,{ink:s.ink||c.ink,align:s.align,bold:s.bold,size,spans:item.spans});
        }else page.texts.push(item);
      }
    }
    page.figures.sort((a,b)=>b.w*b.h-a.w*a.h);
    const parents=page.figures.filter(q=>!q.frame).reverse();
    for(const q of [...page.texts,...crops.map(c=>c.box),...page.figures]){
      if(q.frame)continue;
      const parent=parents.find(b=>b.w*b.h>q.w*q.h*1.01&&q.x>=b.x&&q.y>=b.y&&q.x+q.w<=b.x+b.w+.01&&q.y+q.h<=b.y+b.h+.01);
      if(parent)q.parent=parent.name;
    }
    return {page,writer,crops,map,fmt};
  }
  function inspect(input,options={}) {
    const m=Array.isArray(input)?combine(input):parse(input);
    if(options.image||m.regions.some(r=>!Array.isArray(r)||r.length>7||Array.isArray(r[6])||r[6]?.p||r[6]?.r)){
      const {regions}=prepare(m,options);
      const count={image:m.image,texts:0,shapes:0,visuals:0,tables:new Set(regions.filter(v=>v.gridRow).map(v=>v.gridRow.id)).size};
      for(const r of regions)if(!r.gridRow)count[/^\[shape/i.test(r.style)?'shapes':/^\[visual/i.test(r.style)?'visuals':'texts']++;
      return count;
    }
    const {page,crops,map}=model(input,options);
    return {image:map.image,texts:page.texts.length,shapes:page.figures.length,visuals:crops.length,tables:page.tables.length};
  }
  async function convert(input,options={}) {
    if(options.image)return (await render(input,options)).blob;
    const {page,writer,crops,fmt}=model(input,options);
    for(const {box,rect} of crops){
      check(typeof options.crop==='function','[visual] needs the source image or a crop function');
      const bytes=await options.crop(...rect);
      check(bytes instanceof Uint8Array && bytes.length>24 && bytes[0]===137 && bytes[1]===80,'Expected PNG crop bytes');
      page.assets.push({...box,bytes,file:'crop-'+page.assets.length+'.png'});
    }
    return writer.write(page,fmt,options);
  }
  return Object.freeze({convert,render,imageInfo,inspect,prompt,parse,combine,presets:Object.freeze(presets)});
});
