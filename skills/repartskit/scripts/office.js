// SPDX-License-Identifier: MIT
// Native OOXML writers. The private page model uses a width of 960 at 96 dpi.
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory;
  else root.RePartsOffice = factory;
})(globalThis, function createWriters(measure, font) {
  'use strict';
  font ||= 'Yu Gothic';
  function need(ok, message) { if (!ok) throw new Error(message); }

  const utf = new TextEncoder();
  const crcTable=Array.from({length:256},(_,i)=>{
    for(let bit=0;bit<8;bit++)i=i&1?(i>>>1)^0xedb88320:i>>>1;
    return i>>>0;
  });
  function zip(parts,type='application/zip',compressed=null){
    const body=[],central=[];
    let offset=0,cdSize=0;
    function fields(...items){
      const a=new Uint8Array(items.reduce((n,x)=>n+(Array.isArray(x)?4:2),0)),v=new DataView(a.buffer);
      let i=0;
      for(const x of items)if(Array.isArray(x)){v.setUint32(i,x[0],true);i+=4;}else{v.setUint16(i,x,true);i+=2;}
      return a;
    }
    const entries=Object.entries(parts);
    need(entries.length<65535,'ファイル数が多すぎます。分割して保存してください。');
    for(let [key,data] of entries){
      if(typeof data==='string')data=utf.encode(data);
      const name=utf.encode(key);
      let crc=-1;
      for(let i=0;i<data.length;i++)crc=(crc>>>8)^crcTable[(crc^data[i])&255];
      const packed=compressed?.get(key),payload=packed||data;
      const common=[20,2048,packed?8:0,0,33,[~crc],[payload.length],[data.length],name.length,0];
      const local=fields([0x04034b50],...common);
      const dir=fields([0x02014b50],20,...common,0,0,0,[0],[offset]);
      body.push(local,name,payload);central.push(dir,name);
      offset+=local.length+name.length+payload.length;cdSize+=dir.length+name.length;
      need(offset+cdSize<0xffffffff,'ファイルが大きすぎます。分割して保存してください。');
    }
    return new Blob([...body,...central,fields([0x06054b50],0,0,entries.length,entries.length,[cdSize],[offset],0)],{type});
  }
  const esc=s=>String(s).replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]/g,'').replaceAll('&','&amp;').replaceAll('<','&lt;').replaceAll('>','&gt;').replaceAll('"','&quot;');
  const primitives={rect:'四角形',roundRect:'角丸四角形',ellipse:'楕円・円',diamond:'ひし形',rightArrow:'右矢印',leftArrow:'左矢印',downArrow:'下矢印',upArrow:'上矢印',triangle:'三角形',rtTriangle:'直角三角形',parallelogram:'平行四辺形',trapezoid:'台形',pentagon:'五角形',hexagon:'六角形',octagon:'八角形',chevron:'山形',homePlate:'五角形矢印',leftRightArrow:'左右矢印',upDownArrow:'上下矢印',plus:'十字形',star5:'五芒星',can:'円柱',flowChartDocument:'フローチャートの書類',wedgeRectCallout:'左向きの四角い吹き出し',wedgeRoundRectCallout:'角丸吹き出し',flowChartTerminator:'開始・終了',flowChartPredefinedProcess:'定義済み処理',flowChartManualInput:'手入力',flowChartManualOperation:'手作業',flowChartDelay:'遅延',flowChartOffpageConnector:'他ページ結合子',flowChartPreparation:'準備',flowChartInputOutput:'入出力',flowChartMultidocument:'複数書類',foldedCorner:'紙の折り返し',round2SameRect:'上の両角が丸い四角形',round1Rect:'右上だけ角丸',round2DiagRect:'対角の角丸',snip1Rect:'右上の角落とし',snip2SameRect:'上の両角落とし',snip2DiagRect:'対角の角落とし',leftBrace:'左中括弧',rightBrace:'右中括弧',leftBracket:'左角括弧',rightBracket:'右角括弧',donut:'ドーナツ',star4:'四芒星',star8:'八芒星',quadArrow:'四方向矢印',notchedRightArrow:'切り込み付き右矢印',stripedRightArrow:'縞付き右矢印',cloud:'雲',wedgeEllipseCallout:'楕円吹き出し',bentArrow:'直角に曲がる矢印',circularArrow:'円環矢印'};
  const shapeTypes={...primitives,cyclePair:'循環矢印（上下2本）'};
  function styledLines(text,spans,ink,markers=[]){
    const marks=markers||[],colors=spans||[];
    let off=0,i=0,j=0;
    return text.split('\n').map(raw=>{
      const end=off+raw.replace(/\r$/,'').length,seq=[];
      while(off<end){
        while(colors[i]?.[1]<=off)i++;
        while(marks[j]?.[1]<=off)j++;
        const c=colors[i],m=marks[j],fg=c?.[0]<=off,bg=m?.[0]<=off;
        const stop=Math.min(end,c?.[fg?1:0]??end,m?.[bg?1:0]??end);
        seq.push([text.slice(off,stop),fg?c[2]:ink,fg?c[3]:undefined,bg?m[2]:undefined]);
        off=stop;
      }
      if(!seq.length)seq.push(['',ink]);
      off=end+(raw.endsWith('\r')?2:1);return seq;
    });
  }
  const dashPatterns={solid:[],dot:[1,2],dash:[4,3],lgDash:[8,3],dashDot:[4,3,1,3],lgDashDotDot:[8,3,1,3,1,3]};
  const cyclePath=[[0,500],[0,98,467,-155,812,104],[862,42],[951,301],[676,245],[731,186],
    [455,-4,111,183,111,500]];
  function labelCandidate(shape,txt){
    if(!shape.fill||shape.frame||shape.flipH||shape.flipV||!['rect','roundRect','ellipse'].includes(shape.preset))return false;
    if(txt.boxFill||txt.rich||txt.vertical||txt.gridLines||txt.align!=='center'||!txt.text.trim()||txt.text.includes('\n')||txt.text.length>24)return false;
    const cx=Math.abs(txt.x+txt.w/2-shape.x-shape.w/2),cy=Math.abs(txt.y+txt.h/2-shape.y-shape.h/2);
    if(cx>Math.min(3,shape.w*.065)||cy>Math.min(3,shape.h*.09))return false;
    const f=txt.size*4/3;
    measure.font=(txt.bold?'bold ':'')+f+'px "'+font+'","Noto Sans CJK JP",sans-serif';
    const width=measure.measureText(txt.text).width;
    const limit=shape.preset==='ellipse'?.68:shape.preset==='roundRect'?.82:.96;
    const maxEm=shape.preset==='ellipse'?(/^[0-9]$/.test(txt.text)?.72:.64):.82;
    return width<=shape.w*limit&&f<=shape.h*maxEm&&f>=shape.h*.22;
  }
  // A grid uses shared edge coordinates and zero-based, non-overlapping spans.
  function gridOwners(t){
    const owners=t.cells.map((row,r)=>row.map((v,c)=>({r,c,h:1,w:1})));
    for(const [r,c,h,w] of t.merge){
      need(r>=0&&c>=0&&h>=1&&w>=1&&r+h<=owners.length&&c+w<=owners[0].length,'結合セルの範囲を確認してください。');
      const root={r,c,h,w};
      for(let i=r;i<r+h;i++)for(let j=c;j<c+w;j++){
        const a=owners[i][j];need(a.h===1&&a.w===1,'結合範囲が重なっています。');owners[i][j]=root;
      }
    }
    return owners;
  }
  function gridRich(t,{r,c,h,w}){
    let text='';const spans=[],markers=[],slices=[];
    for(let k=r;k<r+h;k++){
      let rowUsed=false;
      for(const v of t.cells[k].slice(c,c+w)){
        if(!v.text)continue;
        if(text)text+=rowUsed?' ':'\n';
        const p=text.length;
        for(const [a,b,col,bold] of v.spans||[])spans.push([a+p,b+p,col,bold]);
        for(const [a,b,col] of v.markers||[])markers.push([a+p,b+p,col]);
        text+=v.text;rowUsed=true;slices.push([v,p,text.length]);
      }
    }
    return {text,spans,markers,slices};
  }
  function gridVisit(t,fn){
    const owners=gridOwners(t);
    owners.forEach((row,r)=>row.forEach(({r:i,c:j,h,w},c)=>{
      if(i!==r||j!==c)return;
      const box={x:t.x[c],y:t.y[r],w:t.x[c+w]-t.x[c],h:t.y[r+h]-t.y[r]};
      const raw=t.cells[r][c],{text,spans,markers}=gridRich(t,{r,c,h,w}),cell={...raw,spans,markers};
      fn(cell,box,r,c,text,raw);
    }));
  }
  function gridPadding(b){return Math.min(b.w/5,7);}
  const gridSegments=typeof Intl!=='undefined'&&Intl.Segmenter?new Intl.Segmenter('ja',{granularity:'grapheme'}):null;
  // An inferred boundary is a UTF-16 offset in the original string. Keep explicit
  // newlines and run offsets, even if only some of the breaks are missing.
  function gridLayout(cell,b,text){
    const hint=cell.lineHints?.text===text?cell.lineHints:null;
    const cuts=cell.wrap!=='fixed'&&hint?.cuts,ends=cuts?[0,...cuts,text.length]:null;
    const sourceLines=ends?ends.slice(1).map((b,i)=>{
      const a=ends[i];
      if(text[b-1]==='\n')b--;
      const spans=(cell.spans||[]).filter(([l,r])=>l<b&&r>a).map(([l,r,c,v])=>[Math.max(0,l-a),Math.min(b,r)-a,c,v]);
      const marks=(cell.markers||[]).filter(([l,r])=>l<b&&r>a).map(([l,r,c])=>[Math.max(0,l-a),Math.min(b,r)-a,c]);
      return styledLines(text.slice(a,b),spans,cell.ink,marks)[0];
    }):styledLines(text,cell.spans,cell.ink,cell.markers),hard=sourceLines.length>1;
    const room=Math.max(1,(b.w-2*gridPadding(b)-1)*.91),height=Math.max(1,b.h-3);
    const hints=hint?.cuts&&!cuts?null:hint;
    const sizes=hints?.sizes;
    const widths=new Map();
    function width(s,bold){
      const k=(bold?'1':'0')+s;
      if(!widths.has(k)){measure.font=(bold?'bold ':'')+'100px "'+font+'","Noto Sans CJK JP",sans-serif';widths.set(k,measure.measureText(s).width/100);}
      return widths.get(k);
    }
    const maxSize=cell.size||14, mayWrap=!hard&&cell.wrap!=='fixed';
    const headerNote=cell.isHeader&&!cell.manualSize&&sourceLines.length>1&&/^[（(]/.test(sourceLines[1].map(v=>v[0]).join(''));
    const logical=sourceLines.map((seq,i)=>{
      const label=i===0&&hints?.label;
      if(label&&!cell.manualBold)seq=seq.map(([s,c,,m])=>[s,c,true,m]);
      const size=Math.max(1,Math.min(maxSize,headerNote&&i?Math.min(sizes?.[i]||maxSize,maxSize*.75):sizes?.[i]||maxSize));
      return {seq,size,label,face:label==='roman'?'Times New Roman':null,wide:seq.reduce((v,[s,,b])=>v+width(s,b||cell.bold),0)};
    });
    // Only unlabeled long lines may acquire extra breaks. Keep existing breaks, including empty lines.
    const unitList=[];
    if(mayWrap&&logical[0].wide*logical[0].size*4/3>room*(sizes?1.55:1.32)){
      for(const [s,c,bold,mark] of logical[0].seq){
        for(const ch of gridSegments?Array.from(gridSegments.segment(s),p=>p.segment):Array.from(s))
          unitList.push([ch,c,bold,width(ch,cell.bold||bold),mark]);
      }
    }
    const punct=/^[、。，．・：；？！）」』】〉》ーぁぃぅぇぉゃゅょっァィゥェォャュョッ]/,opening=/[（「『【〈《]$/;
    function wrapped(size){
      const limit=room/(size*4/3),rows=[];let a=0;
      while(a<unitList.length){
        let i=a,wt=0,good=0;
        while(i<unitList.length){
          const [ch,,,w]=unitList[i];
          if(i>a&&wt+w>limit)break;
          wt+=w;i++;
          const next=unitList[i]?.[0]||'';
          if(!opening.test(ch)&&!punct.test(next)&&!(/[a-zA-Z0-9]$/.test(ch)&&/^[a-zA-Z0-9]/.test(next)))good=i;
        }
        const end=i===unitList.length?i:good>a?good:i,seq=[];
        for(let j=a;j<end;j++){const [s,c,bold,,mark]=unitList[j],tail=seq.at(-1);if(tail&&tail[1]===c&&tail[2]===bold&&tail[3]===mark)tail[0]+=s;else seq.push([s,c,bold,mark]);}
        rows.push({seq,size});a=end;
      }
      return rows;
    }
    let result;
    if(unitList.length){
      let lo=1,hi=logical[0].size;
      for(let i=0;i<11;i++){const m=(lo+hi)/2;if(wrapped(m).length*m*1.6<=height)lo=m;else hi=m;}
      result=wrapped(Math.floor(lo*10)/10);
    }else{
      const ratio=Math.min(1,...logical.map(v=>room*.75/Math.max(.01,v.wide*v.size)));
      result=logical.map((v,i)=>({...v,size:Math.max(1,v.size*((v.label||headerNote&&i===0)?Math.min(1,room*.75/Math.max(.01,v.wide*v.size)):ratio))}));
    }
    const shrink=Math.min(1,height/result.reduce((n,v)=>n+v.size*1.6,0));
    for(const v of result){v.size=Math.max(1,Math.floor(v.size*shrink*10)/10);v.pitch=Math.round(v.size*1.22*100)/100;}
    return result;
  }
  // Emit explicit paragraph spacing and a font for empty lines, across both export paths.
  function gridParagraphs(lines,alignment,color,bold,face){
    const style=(name,size,ink,b,mark,typeface)=>'<a:'+name+' lang="ja-JP" sz="'+Math.round(size*100)+'" b="'+(b?1:0)+'"><a:solidFill><a:srgbClr val="'+esc((ink||color).slice(1))+'"/></a:solidFill>'+(mark?'<a:highlight><a:srgbClr val="'+esc(mark.slice(1))+'"/></a:highlight>':'')+'<a:latin typeface="'+esc(typeface||face)+'"/><a:ea typeface="'+esc(typeface||face)+'"/></a:'+name+'>';
    return lines.map(v=>'<a:p><a:pPr algn="'+alignment+'"><a:lnSpc><a:spcPts val="'+Math.round(v.pitch*100)+'"/></a:lnSpc><a:spcBef><a:spcPts val="0"/></a:spcBef><a:spcAft><a:spcPts val="0"/></a:spcAft><a:buNone/></a:pPr>'+v.seq.map(([s,c,b,m])=>s?'<a:r>'+style('rPr',v.size,c,b||bold,m,v.face)+'<a:t>'+esc(s)+'</a:t></a:r>':'').join('')+style('endParaRPr',v.size,color,bold||(v.label&&v.seq[0]?.[2]),null,v.face)+'</a:p>').join('');
  }
  function gridPages(pages,key){
    return pages.map(p=>{
      if(!p.tables?.length)return p;
      const figures=p.figures.slice(),texts=p.texts.slice(),standard=[];
      for(const [index,t] of p.tables.entries()){
        if(t.mode==='image')continue;
        if(key==='native'&&t.mode!=='shapes'){standard.push(t);continue;}
        gridVisit(t,(cell,b,r,c,text)=>{
          const name='Grid '+(index+1)+' • '+(r+1)+'-'+(c+1);
          figures.push({...b,name,preset:'rect',line:t.weight?t.line:null,weight:t.weight,fill:cell.fill});
          if(!text)return;
          const gridLines=gridLayout(cell,b,text),size=gridLines[0].size,th=Math.min(b.h,gridLines.reduce((n,v)=>n+v.pitch*4/3,0)+2);
          const pad=gridPadding(b);
          texts.push({...b,x:b.x+pad,w:b.w-pad*2,y:b.y+(cell.valign==='top'?0:cell.valign==='bottom'?b.h-th:(b.h-th)/2),h:th,parent:name,name:name+' text',text,spans:cell.spans,size,gridLines,typeface:font,color:cell.ink,bold:cell.bold,align:cell.align});
        });
      }
      return {...p,figures,texts,standard};
    });
  }

  function officeGeometry(tag,group){
    const rgb=hex=>tag('a:srgbClr',{val:hex.toUpperCase()});
    function solid(color){
      if(!color)return tag('a:noFill');
      need(/^#[0-9a-f]{6}$/i.test(color),'色の形式が不正です。');
      return group('a:solidFill',rgb(color.slice(1)));
    }
    function shapePaint(q){
      if(!q.fill||!q.fillTo||!['x','y'].includes(q.gradient))return solid(q.fill);
      const stop=(pos,c)=>tag('a:gs',{pos},rgb(c.slice(1)));
      return tag('a:gradFill',{rotWithShape:1},group('a:gsLst',stop(0,q.fill)+stop(100000,q.fillTo))+
        tag('a:lin',{ang:q.gradient==='x'?0:5400000,scaled:1}));
    }
    function geometry(prst,adj,tip=.125,shaft){
      if(prst==='cycleHalf'){
        const commands=cyclePath.map((row,i)=>{
          let pts='';
          for(let j=0;j<row.length;j+=2)pts+=tag('a:pt',{x:row[j],y:row[j+1]});
          return group(!i?'a:moveTo':row.length===2?'a:lnTo':'a:cubicBezTo',pts);
        }).join('')+tag('a:close');
        return group('a:custGeom',tag('a:avLst')+tag('a:gdLst')+tag('a:ahLst')+tag('a:cxnLst')+
          tag('a:rect',{l:'l',t:'t',r:'r',b:'b'})+group('a:pathLst',tag('a:path',{w:1000,h:500},commands)));
      }
      need(Object.hasOwn(primitives,prst),'未対応の図形です。');
      if(prst==='wedgeRectCallout')return tag('a:prstGeom',{prst},group('a:avLst',tag('a:gd',{name:'adj1',fmla:'val '+Math.round(-50000-100000*tip/(1-tip))})+tag('a:gd',{name:'adj2',fmla:'val 0'})));
      // PowerPoint can stop reading the shape tree at a partially specified
      // arrow. Keep both handles in preset order, including default values.
      const double=prst==='leftRightArrow'||prst==='upDownArrow';
      if(double||(shaft&&['leftArrow','rightArrow'].includes(prst))){
        const width=double?50000:Math.round(shaft*100000);
        const head=double?30000:50000;
        return tag('a:prstGeom',{prst},group('a:avLst',
          tag('a:gd',{name:'adj1',fmla:'val '+width})+tag('a:gd',{name:'adj2',fmla:'val '+head})));
      }
      return tag('a:prstGeom',{prst},prst==='roundRect'&&adj!=null?group('a:avLst',tag('a:gd',{name:'adj',fmla:'val '+adj})):tag('a:avLst'));
    }
    return {rgb,solid,geometry,shapePaint};
  }
  // RePartsKit's OOXML writer. Only needs the validated page model, preset list,
  // XML escaping and ZIP utilities. Never reads a slide template.
  // Deflate XML only. PNG already has internal compression. Older browsers
  // can still use the same package graph with stored ZIP entries.
  async function presentationZip(parts,mime){
    const packed=new Map();
    if(typeof CompressionStream==='function'&&typeof Response==='function'){
      let supported=false;
      try{new CompressionStream('deflate-raw');supported=true;}catch{}
      if(supported)for(const [key,data] of Object.entries(parts)){
        if(typeof data!=='string')continue;
        const stream=new Blob([data]).stream().pipeThrough(new CompressionStream('deflate-raw'));
        packed.set(key,new Uint8Array(await new Response(stream).arrayBuffer()));
      }
    }
    return zip(parts,mime,packed);
  }
  async function nativeDeck(pages){
    const paper=Object.create(null);
    const root='http://schemas.openxmlformats.org/';
    const relBase=root+'officeDocument/2006/relationships';
    const schema={'xmlns:p':root+'presentationml/2006/main','xmlns:a':root+'drawingml/2006/main','xmlns:r':relBase};
    const tag=(name,attrs={},children=null)=>{
      const start='<'+name+Object.entries(attrs).map(([k,v])=>' '+k+'="'+esc(v)+'"').join('');
      return children===null?start+'/>':start+'>'+children+'</'+name+'>';
    };
    const group=(name,inside)=>tag(name,{},inside);
    const unit=n=>{need(Number.isFinite(n),'座標が不正です。');return Math.round(9525*n);};
    const header='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
    const listing=[];
    const mime='application/vnd.openxmlformats-officedocument.';
    function part(key,type,body){
      need(!paper[key],'PPTXの部品名が重複しています。');
      paper[key]=header+body;
      listing.push(tag('Override',{PartName:'/'+key,ContentType:mime+(type==='theme'?'':'presentationml.')+type+'+xml'}));
    }
    function properties(path,contentType,xml){
      paper[path]=header+xml;
      listing.push(tag('Override',{PartName:'/'+path,ContentType:contentType}));
    }
    function connect(key){
      const rows=[];
      const split=key.lastIndexOf('/')+1;
      const name=key.slice(0,split)+'_rels/'+key.slice(split)+'.rels';
      return {
        add(kind,target){
          const Id='rId'+(1+rows.length);
          rows.push(tag('Relationship',{Id,Type:kind==='core-properties'?root+'package/2006/relationships/metadata/core-properties':relBase+'/'+kind,Target:target}));
          return Id;
        },
        close(){paper[name]=header+tag('Relationships',{xmlns:root+'package/2006/relationships'},rows.join(''));}
      };
    }
    const {rgb,solid,geometry,shapePaint}=officeGeometry(tag,group);
    const rootTransform=group('a:xfrm',tag('a:off',{x:0,y:0})+tag('a:ext',{cx:0,cy:0})+
      tag('a:chOff',{x:0,y:0})+tag('a:chExt',{cx:0,cy:0}));
    const space=()=>group('p:nvGrpSpPr',tag('p:cNvPr',{id:1,name:''})+tag('p:cNvGrpSpPr')+tag('p:nvPr'))+group('p:grpSpPr',rootTransform);
    const inherit=group('p:clrMapOvr',tag('a:masterClrMapping'));
    const empty=group('p:spTree',space());
    const pack=connect('');
    // Package metadata is intentionally independent of the user's file,
    // device, account and local paths.
    pack.add('core-properties','docProps/core.xml');
    pack.add('extended-properties','docProps/app.xml');
    properties('docProps/core.xml','application/vnd.openxmlformats-package.core-properties+xml',
      tag('cp:coreProperties',{'xmlns:cp':root+'package/2006/metadata/core-properties','xmlns:dc':'http://purl.org/dc/elements/1.1/'},
        group('dc:language','ja-JP')+group('cp:revision','1')));
    properties('docProps/app.xml',mime+'extended-properties+xml',
      tag('Properties',{xmlns:root+'officeDocument/2006/extended-properties'},
        group('Slides',String(pages.length))+group('Application','RePartsKit')));
    pack.add('officeDocument','ppt/presentation.xml');pack.close();

    // Design defaults for objects inserted later in a presentation.
    const palette={dk1:'152F3D',lt1:'FFFFFF',dk2:'264C5A',lt2:'EFF5F6',accent1:'11695F',accent2:'315BA8',accent3:'CA6626',accent4:'7554A3',accent5:'0086A1',accent6:'849037',hlink:'164DB0',folHlink:'733E8E'};
    const colors=tag('a:clrScheme',{name:'RePartsKit'},Object.entries(palette).map(([k,v])=>group('a:'+k,rgb(v))).join(''));
    const typeface=(k,name)=>group('a:'+k+'Font',tag('a:latin',{typeface:name})+tag('a:ea',{typeface:'Yu Gothic'})+tag('a:cs',{typeface:'Arial'})+tag('a:font',{script:'Jpan',typeface:'Yu Gothic'}));
    const fonts=tag('a:fontScheme',{name:'RePartsKit'},typeface('major','Calibri')+typeface('minor','Calibri'));
    const themeFill=amount=>group('a:solidFill',tag('a:schemeClr',{val:'phClr'},amount?tag('a:tint',{val:amount}):null));
    const fills=group('a:fillStyleLst',[0,72000,43000].map(themeFill).join(''));
    const lines=group('a:lnStyleLst',[9525,19050,28575].map(w=>tag('a:ln',{w},themeFill(0)+tag('a:prstDash',{val:'solid'})+tag('a:round'))).join(''));
    const effects=group('a:effectStyleLst',group('a:effectStyle',tag('a:effectLst')).repeat(3));
    const backs=group('a:bgFillStyleLst',[0,22000,8000].map(themeFill).join(''));
    const formats=tag('a:fmtScheme',{name:'RePartsKit'},fills+lines+effects+backs);
    part('ppt/theme/theme1.xml','theme',tag('a:theme',{'xmlns:a':schema['xmlns:a'],name:'RePartsKit Native'},group('a:themeElements',colors+fonts+formats)));
    const master='ppt/slideMasters/slideMaster1.xml',layout='ppt/slideLayouts/slideLayout1.xml';
    const masterR=connect(master),layoutR=connect(layout);
    masterR.add('theme','../theme/theme1.xml');
    const blankId=masterR.add('slideLayout','../slideLayouts/slideLayout1.xml');
    masterR.close();
    layoutR.add('slideMaster','../slideMasters/slideMaster1.xml');layoutR.close();
    const map={bg1:'lt1',tx1:'dk1',bg2:'lt2',tx2:'dk2'};
    for(const key of Object.keys(palette).slice(4))map[key]=key;
    const defaultPage=group('p:cSld',group('p:bg',group('p:bgPr',solid('#FFFFFF')))+empty);
    part(master,'slideMaster',tag('p:sldMaster',schema,defaultPage+tag('p:clrMap',map)+group('p:sldLayoutIdLst',tag('p:sldLayoutId',{id:2147483649,'r:id':blankId}))));
    part(layout,'slideLayout',tag('p:sldLayout',{...schema,type:'blank',preserve:1},tag('p:cSld',{name:'白紙'},empty)+inherit));

    function placement(obj,container=false){
      const width=unit(obj.w),height=unit(obj.h);
      need(width>0&&height>0,'幅または高さが0の要素があります。');
      const start={x:unit(obj.x),y:unit(obj.y)},size={cx:width,cy:height};
      return tag('a:xfrm',{...(!container&&obj.flipH?{flipH:1}:{}),...(!container&&obj.flipV?{flipV:1}:{})},tag('a:off',start)+tag('a:ext',size)+(container?tag('a:chOff',start)+tag('a:chExt',size):''));
    }
    function textBody(t){
      const alignment={center:'ctr',right:'r',left:'l'}[t.align]||'l';
      const para=tag('a:pPr',{algn:alignment},group('a:lnSpc',tag('a:spcPct',{val:100000}))+tag('a:buNone'));
      const font={typeface:t.typeface};
      const runs=(color,bold,mark)=>tag('a:rPr',{lang:'ja-JP',sz:Math.round(100*t.size),...(t.spacing?{spc:t.spacing}:{}),b:bold||t.bold?1:0},solid(color)+(mark?group('a:highlight',rgb(mark.slice(1))):'')+tag('a:latin',font)+tag('a:ea',font));
      const body=t.rich?t.rich.map(p=>{
        const pp=tag('a:pPr',{algn:{left:'l',center:'ctr',right:'r'}[p.align]||'l'},
          group('a:lnSpc',tag('a:spcPct',{val:Math.round(p.gap*1000)}))+group('a:spcBef',tag('a:spcPts',{val:0}))+group('a:spcAft',tag('a:spcPts',{val:0}))+tag('a:buNone'));
        const fragments=p.runs.map(r=>{
          const family={typeface:r.face};
          const pr=tag('a:rPr',{lang:'ja-JP',sz:Math.round(100*r.size),b:r.bold?1:0},solid(r.ink)+
            (r.mark?group('a:highlight',rgb(r.mark.slice(1))):'')+tag('a:latin',family)+tag('a:ea',family));
          return group('a:r',pr+group('a:t',esc(r.text)));
        }).join('');
        return group('a:p',pp+fragments+tag('a:endParaRPr',{lang:'ja-JP',sz:Math.round(100*p.runs.at(-1).size)}));
      }).join(''):t.gridLines?gridParagraphs(t.gridLines,alignment,t.color,t.bold,t.typeface):styledLines(t.text,t.spans,t.color,t.markers).map(seq=>group('a:p',para+seq.map(([line,color,bold,mark])=>group('a:r',runs(color,bold,mark)+group('a:t',esc(line)))).join(''))).join('');
      const attributes={wrap:'none',anchor:'ctr',lIns:0,tIns:unit(t.topInset||0),rIns:0,bIns:0};
      if(t.vertical){
        attributes.vert='eaVert';
        if(t.align==='center')attributes.anchorCtr=1;
      }
      const frame=tag('a:bodyPr',attributes,tag('a:normAutofit'));
      return group('p:txBody',frame+tag('a:lstStyle')+body);
    }
    function pageXml(page,index,refs){
      let serial=1,bg='';
      const embedded=new Map();
      function props(kind,name,flag={}){
        return group('p:nv'+kind+'Pr',tag('p:cNvPr',{id:++serial,name})+tag('p:cNv'+kind+'Pr',flag)+tag('p:nvPr'));
      }
      function renderTable(t){
        const spans=gridOwners(t),caption=new Map();
        gridVisit(t,(cell,b,r,c,text,raw)=>caption.set(raw,{text,spans:cell.spans,lines:gridLayout(cell,b,text)}));
        const tableCols=group('a:tblGrid',t.x.slice(1).map((x,c)=>tag('a:gridCol',{w:unit(x)-unit(t.x[c])})).join(''));
        const tableRows=t.cells.map((row,r)=>{
          const cells=row.map((cell,c)=>{
            const owner=spans[r][c],attr={};
            if(owner.c!==c)attr.hMerge=1;else if(owner.w>1)attr.gridSpan=owner.w;
            if(owner.r!==r)attr.vMerge=1;else if(owner.h>1)attr.rowSpan=owner.h;
            const rootCell=t.cells[owner.r][owner.c],info=caption.get(rootCell);
            const align={left:'l',center:'ctr',right:'r'}[rootCell.align];
            const pos={top:'t',middle:'ctr',bottom:'b'}[rootCell.valign];
            const lines=caption.has(cell)?info.lines:[{size:1,pitch:1.22,seq:[]}];
            const para=caption.has(cell)&&info.text?gridParagraphs(lines,align,rootCell.ink,rootCell.bold,font):
              group('a:p',tag('a:pPr')+tag('a:endParaRPr',{lang:'ja-JP',sz:Math.max(100,Math.round(100*lines[0].size))}));
            const text=group('a:txBody',tag('a:bodyPr',{wrap:'none'})+tag('a:lstStyle')+para);
            const edges=['L','R','T','B'].map(side=>tag('a:ln'+side,{w:unit(t.weight)},solid(t.weight?t.line:null))).join('');
            const margin=unit(gridPadding({w:t.x[owner.c+owner.w]-t.x[owner.c]}));
            const props=tag('a:tcPr',{marL:margin,marR:margin,marT:unit(1),marB:unit(1),anchor:pos},edges+solid(rootCell.fill));
            return tag('a:tc',attr,text+props);
          }).join('');
          return tag('a:tr',{h:unit(t.y[r+1])-unit(t.y[r])},cells);
        }).join('');
        const content=group('a:tbl',tag('a:tblPr')+tableCols+tableRows);
        const graph=group('a:graphic',tag('a:graphicData',{uri:root+'drawingml/2006/table'},content));
        const pos=group('p:xfrm',tag('a:off',{x:unit(t.x[0]),y:unit(t.y[0])})+tag('a:ext',{cx:unit(t.x.at(-1))-unit(t.x[0]),cy:unit(t.y.at(-1))-unit(t.y[0])}));
        return group('p:graphicFrame',props('GraphicFrame',t.name)+pos+graph);
      }

      // PowerPoint paints each group as one contiguous block. In preview order,
      // append each part to the nearest safe group. Never move it behind an
      // overlapping part just to keep it with its inferred parent.
      const placed=new Map(),owners=new Map(),order=[];
      function bounds(kind,q){
        const pad=(kind==='table'||q.line)?(q.weight||0)/2:0;
        const [x,y,r,b]=kind==='table'?[q.x[0],q.y[0],q.x.at(-1),q.y.at(-1)]:[q.x,q.y,q.x+q.w,q.y+q.h];
        return {x:x-pad,y:y-pad,r:r+pad,b:b+pad};
      }
      function add(kind,item){
        const box=bounds(kind,item);
        let owner=owners.get(item.parent),at=order.length;
        // Only entries AFTER the candidate subtree would be crossed. Try
        // the next enclosing group if one of those entries blocks insertion.
        if(owner){
          const limit=order.length;
          while(owner){
            const end=order.lastIndexOf(owner.tail,limit-1)+1;
            let blocked=false;
            for(let i=end;i<limit;i++){
              const b=order[i].box;
              if(box.x<b.r&&b.x<box.r&&box.y<b.b&&b.y<box.b){blocked=true;break;}
            }
            if(!blocked){at=end;break;}
            const tail=owner.tail;
            do{owner=owner.owner;}while(owner&&owner.tail===tail);
          }
        }
        const node={kind,item,box,owner},key=owner?.item.name;
        if(!placed.has(key))placed.set(key,[]);
        placed.get(key).push(node);
        const previous=order[at-1];
        order.splice(at,0,node);
        node.tail=node;
        for(let p=owner;p&&p.tail===previous;p=p.owner)p.tail=node;
        if(kind==='shape'||kind==='image')owners.set(item.name,node);
      }
      function picture(a){
        need(/^[a-z0-9-]+\.png$/.test(a.file),'画像の内部名が不正です。');
        const leaf='s'+index+'-'+a.file;
        if(!embedded.has(leaf)){
          paper['ppt/media/'+leaf]=a.bytes;
          embedded.set(leaf,refs.add('image','../media/'+leaf));
        }
        const cut=a.crop;
        const source=cut?tag('a:srcRect',{l:cut.l,t:cut.t,r:cut.r,b:cut.b}):'';
        return tag('a:blip',{'r:embed':embedded.get(leaf)})+source+group('a:stretch',tag('a:fillRect'));
      }
      for(const obj of page.figures||[])if(!obj.frame&&!obj.frontBubble&&!obj.onGrid)add('shape',obj);
      for(const t of page.standard||[])add('table',t);
      for(const obj of page.figures||[])if(obj.onGrid&&!obj.frame&&!obj.frontBubble)add('shape',obj);
      for(const t of page.texts)if(t.barLabel)add('text',t);
      for(const a of page.assets){
        if(a.file==='background.png'&&(a.solid||page.figures?.length||page.standard?.length)){
          const paint=a.solid?solid(a.solid):group('a:blipFill',picture(a));
          bg=group('p:bg',group('p:bgPr',paint+tag('a:effectLst')));
        }else if(!a.artwork)add('image',a);
      }
      for(const obj of page.figures||[])if(obj.frontBubble&&!obj.frame)add('shape',obj);
      for(const obj of page.texts)if(!obj.barLabel)add('text',obj);
      for(const obj of page.figures||[])if(obj.frame)add('shape',obj);
      for(const a of page.assets)if(a.artwork)add('image',a);
      // Flatten in the same paint order. Our group and child coordinates use
      // the same slide origin, so no second geometry transform is necessary.
      function wrapGroup(q,name,content){
        if(page.grouped===false)return content;
        return group('p:grpSp',props('GrpSp',name)+group('p:grpSpPr',placement(q,true))+content);
      }
      function build({kind,item:q}){
        if(kind==='table')return renderTable(q);
        if(kind==='image'||q.compatImage){
          const asset=q.compatImage||q;
          const pic=group('p:pic',props('Pic',q.name)+group('p:blipFill',picture(asset))+group('p:spPr',placement(asset)+geometry('rect')));
          const labels=placed.get(q.name);
          return labels?wrapGroup(q,(q.compatImage?'囲み ':'図版と文字 ')+q.name,pic+labels.map(build).join('')):pic;
        }
        if(kind==='text'){
          const frame=placement(q)+geometry('rect')+solid(q.boxFill)+group('a:ln',tag('a:noFill'));
          return group('p:sp',props('Sp',q.name,{txBox:1})+group('p:spPr',frame)+textBody(q));
        }
        const children=placed.get(q.name);
        if(q.preset==='cyclePair'){
          const halves=[false,true].map(lower=>{
            const reverse=!!q.flipV!==lower;
            const half={...q,y:q.y+(reverse?q.h/2:0),h:q.h/2,flipH:!!q.flipH!==lower,flipV:reverse};
            if(lower&&q.fill&&!q.gradient)half.fill=q.fillTo||q.fill;
            const stroke=tag('a:ln',{w:unit(q.weight)},solid(q.line)+(q.line&&q.dash!=='solid'?tag('a:prstDash',{val:q.dash}):''));
            return group('p:sp',props('Sp',(reverse?'下':'上')+'の矢印 '+q.name)+group('p:spPr',placement(half)+geometry('cycleHalf')+shapePaint(half)+stroke));
          });
          return wrapGroup(q,'循環矢印 '+q.name,halves.join('')+(children||[]).map(build).join(''));
        }
        const candidate=children?.length===1&&children[0].kind==='text'?children[0].item:null;
        const label=page.compactLabels&&candidate&&candidate.parent===q.name&&labelCandidate(q,candidate)?candidate:null;
        const hasKids=!!children&&!label;
        const rect=['wedgeRoundRectCallout','wedgeEllipseCallout'].includes(q.preset)?{...q,y:q.y+(q.flipV?q.h/9:0),h:q.h/1.125}:q.preset==='wedgeRectCallout'?{...q,x:q.x+(q.flipH?0:q.w*(q.tip??.125)),w:q.w*(1-(q.tip??.125))}:q;
        const stroke=tag('a:ln',{w:unit(q.weight)},solid(q.line)+(q.line&&Object.hasOwn(dashPatterns,q.dash)&&q.dash!=='solid'?tag('a:prstDash',{val:q.dash}):''));
        const paint=placement(rect)+geometry(q.preset,q.adj,q.tip,q.shaft)+shapePaint(q)+stroke;
        const shape=group('p:sp',props('Sp',(label?'文字入り ':'')+primitives[q.preset]+' '+q.name)+group('p:spPr',paint)+(label?textBody(label):''));
        return hasKids?wrapGroup(q,'囲み '+q.name,shape+children.map(build).join('')):shape;
      }
      // Group wrappers are built after their children. Give all objects
      // sequential IDs in document order. No animations or connectors use IDs.
      let ordinal=1;
      const content=(placed.get(undefined)||[]).map(build).join('').replace(/<p:cNvPr id="\d+"/g,()=>'<p:cNvPr id="'+(++ordinal)+'"');
      return tag('p:sld',schema,group('p:cSld',bg+group('p:spTree',space()+content))+inherit);
    }
    const key='ppt/presentation.xml',deck=connect(key);
    deck.add('theme','theme/theme1.xml');
    const masterId=deck.add('slideMaster','slideMasters/slideMaster1.xml');
    const slideIds=pages.map((page,i)=>{
      const file='slides/slide'+(i+1)+'.xml';
      const assoc=connect('ppt/'+file);
      assoc.add('slideLayout','../slideLayouts/slideLayout1.xml');
      part('ppt/'+file,'slide',pageXml(page,i+1,assoc));assoc.close();
      return tag('p:sldId',{id:256+i,'r:id':deck.add('slide',file)});
    });
    deck.add('presProps','presProps.xml');
    part('ppt/presProps.xml','presProps',tag('p:presentationPr',schema,tag('p:showPr',{showNarration:1})));
    const masters=group('p:sldMasterIdLst',tag('p:sldMasterId',{id:2147483648,'r:id':masterId}));
    const dimensions=tag('p:sldSz',{cx:unit(960),cy:unit(pages[0].height)})+tag('p:notesSz',{cx:6858000,cy:9144000});
    part(key,'presentation.main',tag('p:presentation',schema,masters+group('p:sldIdLst',slideIds.join(''))+dimensions));
    deck.close();
    const defaults={rels:'application/vnd.openxmlformats-package.relationships+xml',xml:'application/xml',png:'image/png'};
    const baseTypes=Object.entries(defaults).map(([Extension,ContentType])=>tag('Default',{Extension,ContentType})).join('');
    paper['[Content_Types].xml']=header+tag('Types',{xmlns:root+'package/2006/content-types'},baseTypes+listing.join(''));
    return presentationZip(paper,mime+'presentationml.presentation');
  }

  // DOCX export uses the same 960px page model as the slide writer. No template,
  // dynamic HTML, external relationships or remote converter is used.
  function nativeWord(pages,fixed){
    need(pages.length,'Wordに保存するページがありません。');
    const files=Object.create(null),xml='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
    const root='http://schemas.openxmlformats.org/',rel=root+'officeDocument/2006/relationships',pkg=root+'package/2006/';
    const w=root+'wordprocessingml/2006/main',art=root+'drawingml/2006/',wps='http://schemas.microsoft.com/office/word/2010/wordprocessingShape';
    const mime='application/vnd.openxmlformats-officedocument.wordprocessingml.document';
    const tag=(k,a={},b=null)=>'<'+k+Object.entries(a).map(([key,v])=>' '+key+'="'+esc(v)+'"').join('')+(b===null?'/>':'>'+b+'</'+k+'>');
    const group=(k,b)=>tag(k,{},b),W=(k,b)=>group('w:'+k,b),v=(k,val)=>tag('w:'+k,{'w:val':val});
    const col=(c,d='17283C')=>/^#[0-9a-f]{6}$/i.test(c)?c.slice(1).toUpperCase():d;
    const round=x=>{need(Number.isFinite(x),'Wordの座標または文字サイズが不正です。');return Math.round(x);};
    const rels=[],seen=new Map();
    const relationship=(n,kind,target)=>tag('Relationship',{Id:'rId'+n,Type:rel+'/'+kind,Target:target});
    const connect=(kind,target)=>{rels.push(relationship(rels.length+1,kind,target));return 'rId'+rels.length;};
    const links=r=>xml+tag('Relationships',{xmlns:pkg+'relationships'},r.join(''));
    files['_rels/.rels']=links([relationship(1,'officeDocument','word/document.xml')]);
    const fontSpec=tag('w:rFonts',{'w:ascii':'Calibri','w:hAnsi':'Calibri','w:eastAsia':'Yu Gothic','w:cs':'Arial'});
    const mincho=tag('w:rFonts',{'w:ascii':'Times New Roman','w:hAnsi':'Times New Roman','w:eastAsia':'Yu Mincho','w:cs':'Times New Roman'});
    const lang=tag('w:lang',{'w:val':'en-US','w:eastAsia':'ja-JP'});
    const spacing=(line,after=0,rule='exact')=>tag('w:spacing',{'w:before':0,'w:after':after,'w:line':line,'w:lineRule':rule});
    const style=(id,name,size,title=false)=>tag('w:style',{'w:type':'paragraph','w:styleId':id,...(!title?{'w:default':1}:{})},
      v('name',name)+(title?v('basedOn','Normal')+v('next','Normal'):'')+tag('w:qFormat')+
      W('pPr',(title?tag('w:keepNext'):'')+spacing(260,100,'auto')+(title?v('outlineLvl',0):''))+
      W('rPr',fontSpec+(title?tag('w:b'):'')+v('sz',size)+lang));
    files['word/styles.xml']=xml+tag('w:styles',{'xmlns:w':w},style('Normal','Normal',22)+style('Heading1','heading 1',34,true));
    connect('styles','styles.xml');
    files['word/settings.xml']=xml+tag('w:settings',{'xmlns:w':w},W('compat',tag('w:compatSetting',{'w:name':'compatibilityMode','w:uri':'http://schemas.microsoft.com/office/word','w:val':'15'})));
    connect('settings','settings.xml');
    const wide=fixed&&pages[0].height<960;
    const width=wide?16838:11906,height=wide?11906:16838,margin=fixed?540:1134;
    const inner=width-2*margin,room=height-2*margin;
    let id=0;
    const ink=(c,flow)=>{
      const hex=col(c);
      if(!flow)return hex;
      const [r,g,b]=hex.match(/../g).map(x=>parseInt(x,16));
      return .299*r+.587*g+.114*b>178?'17283C':hex;
    };
    const sz=n=>Math.max(2,Math.min(800,round(n*2)));
    function run(text,size,color,bold,mark,flow=false,official=false){
      const props=(official?mincho:fontSpec)+(bold?tag('w:b'):'')+v('color',ink(color,flow&&!mark))+v('sz',sz(size))+
        (mark?tag('w:shd',{'w:val':'clear','w:fill':col(mark)}):'')+lang;
      return W('r',W('rPr',props)+text.split('\t').map(x=>tag('w:t',{'xml:space':'preserve'},esc(x))).join(tag('w:tab')));
    }
    function paragraph(t,lines,space,options={}){
      const p=(options.title?v('pStyle','Heading1'):'')+(options.next?tag('w:keepNext'):'')+
        v('snapToGrid',0)+space+(options.indent||'')+v('jc',({right:'right',center:'center'})[t.align]||'left')+
        W('rPr',v('sz',sz(lines[0]?.size||1)));
      return W('p',W('pPr',p)+(options.leading||'')+lines.map(({seq,size})=>seq.map(([text,color,b,m])=>run(text,size,color,b||t.bold,m,options.flow,options.official)).join('')).join(W('r',tag('w:br'))));
    }
    // Do not deduplicate equal text: the same phrase can be present in multiple regions.
    function rich(t,size){return styledLines(t.text,t.spans,t.color,t.markers).map(seq=>({seq,size}));}
    const line0=W('pPr',spacing(20)+W('rPr',v('sz',2)));
    function pageContent(page,index){
      // Restrict administrative formatting to portrait letters with several
      // independent cues. No paragraph is removed, combined, or rewritten.
      const plain=t=>t.text.replace(/[\\s　]/g,'');
      const subject=t=>t.y<page.height*.5&&t.text.length<150&&/(?:について|に関する|のお知らせ|のお願い|[（(](?:通知|照会|依頼|回答|報告|送付|案内|周知)[）)])/u.test(plain(t))&&(t.bold||t.align==='center'||t.w>430)&&!/[。]$/.test(plain(t));
      const stamp=t=>/^(?:(?:令和|平成|昭和)(?:元|[0-9０-９]{1,2})|[0-9０-９]{4})年[0-9０-９]{1,2}月[0-9０-９]{1,2}日$|^.{1,20}第[0-9０-９]+号$|^事務連絡$/.test(plain(t));
      const addressed=t=>/(?:殿|様|御中|各位)$/.test(plain(t));
      const head=page.texts.filter(t=>t.y<page.height*.42);
      const formal=page.height>1100&&!page.texts.some(t=>t.vertical)&&
        [head.some(stamp),head.some(addressed),page.texts.some(subject),page.texts.some(t=>plain(t)==='記')].filter(Boolean).length>=3;
      const scale=Math.min(inner/960,room/page.height),factor=scale/15;
      const tw=n=>round(n*scale),emu=n=>round(n*scale*635);
      const offsetX=(width-960*scale)/2,offsetY=(height-page.height*scale)/2;
      const {shapePaint,geometry,solid}=officeGeometry(tag,group);
      function table(t){
        const owners=gridOwners(t),n=t.x.length-1;
        need(n>0&&n<=63,'Wordの表は63列までです。表を分けてください。');
        const k=fixed?scale:inner/(t.x[n]-t.x[0]);
        const edge=c=>round((t.x[c]-t.x[0])*k);
        const floating=fixed?tag('w:tblpPr',{'w:vertAnchor':'page','w:horzAnchor':'page','w:tblpX':round(offsetX+t.x[0]*scale),'w:tblpY':round(offsetY+t.y[0]*scale),'w:leftFromText':0,'w:rightFromText':0,'w:topFromText':0,'w:bottomFromText':0})+v('tblOverlap','overlap'):'';
        const border=W('tblBorders',['top','left','bottom','right','insideH','insideV'].map(side=>tag('w:'+side,t.weight&&t.line?{'w:val':'single','w:sz':Math.min(96,Math.max(2,round(t.weight*6*(fixed?factor:1)))),'w:color':col(t.line)}:{'w:val':'nil'})).join(''));
        const pads=W('tblCellMar',['top','left','bottom','right'].map((side,i)=>tag('w:'+side,{'w:type':'dxa','w:w':fixed?(i%2?tw(2):0):(i%2?70:46)})).join(''));
        const props=W('tblPr',floating+tag('w:tblW',{'w:w':edge(n),'w:type':'dxa'})+v('jc','left')+border+tag('w:tblLayout',{'w:type':'fixed'})+pads);
        const grid=W('tblGrid',t.x.slice(1).map((_,c)=>tag('w:gridCol',{'w:w':edge(c+1)-edge(c)})).join(''));
        const rows=t.cells.map((row,r)=>{
          const rowProps=fixed?tag('w:trHeight',{'w:val':tw(t.y[r+1])-tw(t.y[r]),'w:hRule':'exact'}):'';
          const cells=row.map((_,c)=>{
            const o=owners[r][c];if(c!==o.c)return '';
            const a=t.cells[o.r][c],size=edge(c+o.w)-edge(c);
            const tc=tag('w:tcW',{'w:w':size,'w:type':'dxa'})+(o.w>1?v('gridSpan',o.w):'')+
              (o.h>1?v('vMerge',o.r===r?'restart':'continue'):'')+(a.fill?tag('w:shd',{'w:val':'clear','w:fill':col(a.fill)}):'')+
              v('vAlign',({top:'top',bottom:'bottom'})[a.valign]||'center');
            let para=W('p',line0);
            if(o.r===r){
              const b={w:t.x[c+o.w]-t.x[c],h:t.y[r+o.h]-t.y[r]},q={...a,...gridRich(t,o),color:a.ink};
              const icons=inside.get(a)||[];
              let budget=0;
              const leading=icons.map(pic=>{
                const maxH=q.text?(fixed?Math.min(tw(b.h)*.6,(a.size||10)*factor*18):200):(fixed?tw(b.h)*.82:2200);
                const ratio=Math.min(maxH/pic.h,size*(q.text ? 0.23 : 0.8)/(icons.length*pic.w),fixed?scale:15);
                budget+=pic.w*ratio;
                return picture(pic,false,ratio);
              }).join('');
              if(fixed){
                const lines=gridLayout(q,{...b,w:Math.max(1,b.w-budget/scale)},q.text).map(l=>({...l,size:l.size*factor}));
                para=lines.map((l,i)=>paragraph(a,[l],spacing(!q.text&&icons.length?tw(b.h)-1:Math.max(20,round(l.pitch*20*factor))),{leading:i?'':leading})).join('')||para;
              }else{
                const fs=Math.min(11,Math.max(9,a.size||10));
                para=paragraph(a,rich(q,fs),spacing(252,0,'auto'),{leading,flow:!a.fill||col(a.fill)==='FFFFFF'});
              }
            }
            return W('tc',W('tcPr',tc)+para);
          }).join('');
          return W('tr',W('trPr',rowProps+(!r&&row.every(a=>a.isHeader)?tag('w:tblHeader'):''))+cells);
        }).join('');
        return W('tbl',props+grid+rows);
      }
      function drawing(obj,uri,content,cx,cy,back=false,anchor=fixed){
        const serial=++id,name=String(obj.name||'Object '+serial);
        const dims={cx,cy},pos=(axis,num)=>tag('wp:position'+axis,{relativeFrom:'page'},group('wp:posOffset',round(num*635)));
        const location=anchor?tag('wp:simplePos',{x:0,y:0})+pos('H',offsetX+obj.x*scale)+pos('V',offsetY+obj.y*scale):'';
        const items=location+tag('wp:extent',dims)+(anchor?tag('wp:wrapNone'):'')+tag('wp:docPr',{id:serial,name})+tag('wp:cNvGraphicFramePr')+
          group('a:graphic',tag('a:graphicData',{uri},content));
        const attrs=anchor?{distT:0,distB:0,distL:0,distR:0,simplePos:0,relativeHeight:251658240+serial,behindDoc:back?1:0,locked:0,layoutInCell:1,allowOverlap:1}:{};
        return W('r',W('drawing',tag(anchor?'wp:anchor':'wp:inline',attrs,items)));
      }
      function transform(cx,cy,q={}){
        return tag('a:xfrm',{...(q.flipH?{flipH:1}:{}),...(q.flipV?{flipV:1}:{})},tag('a:off',{x:0,y:0})+tag('a:ext',{cx,cy}));
      }
      function picture(q,back=false,inlineScale=0){
        need(q.bytes?.length,'図版の画像データがありません。');
        if(!seen.has(q.bytes)){
          const target='media/image'+(seen.size+1)+'.png';
          files['word/'+target]=q.bytes;seen.set(q.bytes,connect('image',target));
        }
        const mag=inlineScale||(fixed?scale:Math.min(inner/q.w,(room-440)/q.h,15));
        const cx=round(q.w*mag*635),cy=round(q.h*mag*635),cut=q.crop;
        const src=cut?tag('a:srcRect',{l:cut.l,t:cut.t,r:cut.r,b:cut.b}):'';
        const pic=group('pic:pic',group('pic:nvPicPr',tag('pic:cNvPr',{id:id+1,name:q.name})+tag('pic:cNvPicPr'))+
          group('pic:blipFill',tag('a:blip',{'r:embed':seen.get(q.bytes)})+src+group('a:stretch',tag('a:fillRect')))+
          group('pic:spPr',transform(cx,cy)+geometry('rect')));
        return drawing(q,art+'picture',pic,cx,cy,back,fixed&&!inlineScale);
      }
      function shape(q,text=false){
        if(q.preset==='cyclePair'&&!text)return [false,true].map(i=>{
          const rev=!!q.flipV!==i;
          return shape({...q,preset:'cycleHalf',h:q.h/2,y:q.y+(rev?q.h/2:0),flipH:!!q.flipH!==i,flipV:rev,fill:i&&!q.gradient?q.fillTo||q.fill:q.fill});
        }).join('');
        const cx=emu(q.w),cy=emu(q.h);
        const dash=!text&&q.line&&Object.hasOwn(dashPatterns,q.dash)?tag('a:prstDash',{val:q.dash}):'';
        const stroke=tag('a:ln',{w:text?0:emu(q.weight||0)},solid(text?null:q.line)+dash);
        const props=transform(cx,cy,q)+geometry(text?'rect':q.preset,q.adj,q.tip)+(text?tag('a:noFill'):shapePaint(q))+stroke;
        const wrapBody=text&&formal&&!q.gridLines&&q.w>450&&q.h>38&&q.text.length>34&&!q.text.includes('\n')&&!subject(q);
        let box='';
        if(text){
          const size=wrapBody?Math.min(10.5,tw(q.h)/50,tw(q.w)/20*1.8/q.text.length):q.size*factor;
          const lines=q.gridLines?.map(l=>({...l,size:l.size*factor}))||rich(q,size);
          const h=tw(q.vertical?q.w:q.h),pitch=Math.max(12,Math.min(Math.floor(h/lines.length),round(size*24)));
          box=group('wps:txbx',W('txbxContent',paragraph(q,lines,spacing(pitch),{official:formal})));
        }
        const body=tag('wps:bodyPr',{wrap:wrapBody?'square':'none',anchor:'ctr',lIns:0,tIns:emu(q.topInset||0),rIns:0,bIns:0,...(q.vertical?{vert:'eaVert'}:{})},tag('a:noAutofit'));
        const data=group('wps:wsp',tag('wps:cNvSpPr',text?{txBox:1}:{})+group('wps:spPr',props)+box+body);
        return drawing(q,wps,data,cx,cy,!text&&!q.frame);
      }
      const bg=page.assets.find(a=>a.file==='background.png'),images=page.assets.filter(a=>a!==bg);
      const tables=page.standard||page.tables||[],texts=page.texts,figures=page.figures||[];
      // Keep small illustrations inside their table cell, rather than hiding
      // them underneath floating tables or emitting a column of loose icons.
      const inside=new Map(),outside=[];
      for(const q of images){
        const t=tables.find(t=>q.x>=t.x[0]&&q.x+q.w<=t.x.at(-1)&&q.y>=t.y[0]&&q.y+q.h<=t.y.at(-1));
        if(!t){outside.push(q);continue;}
        const x=q.x+q.w/2,y=q.y+q.h/2;
        const edge=t.x.findIndex((v,i)=>i>0&&i<t.x.length-1&&Math.abs(v-x)<.2*q.w);
        const c=edge>0?edge:t.x.findIndex(v=>v>x)-1,r=t.y.findIndex(v=>v>y)-1;
        const a=gridOwners(t)[r][c],cell=t.cells[a.r][a.c];
        if(!inside.has(cell))inside.set(cell,[]);
        inside.get(cell).push(q);
      }
      if(fixed){
        const background=bg?.bytes?picture(bg,true):bg?.solid&&col(bg.solid)!=='FFFFFF'?shape({...bg,preset:'rect',fill:bg.solid}):'';
        const shapes=figures.filter(a=>!a.frame).map(q=>shape(q)).join('');
        const frames=figures.filter(a=>a.frame).map(q=>shape(q)).join('');
        const anchors=background+shapes+outside.map(a=>picture(a)).join('')+texts.map(t=>shape(t,true)).join('')+frames;
        return W('p',line0+anchors)+tables.map(table).join('');
      }
      need(texts.length||tables.length||images.length,'本文にできる文字・表・図版がありません。配置優先モードを選択してください。');
      const parts=[...texts.map(q=>({kind:'text',q})),...tables.map(t=>({kind:'table',q:{x:t.x[0],y:t.y[0],w:t.x.at(-1)-t.x[0],h:t.y.at(-1)-t.y[0],t}})),...outside.map(q=>({kind:'pic',q}))];
      const sizes=texts.map(t=>t.size).sort((a,b)=>a-b),base=sizes[Math.floor((sizes.length-1)/2)]||12;
      const sorted=formal?parts.slice().sort((a,b)=>a.q.y-b.q.y||a.q.x-b.q.x):wordOrder(parts);
      const start=sorted.findIndex(p=>p.kind==='text'&&subject(p.q));
      const marker=sorted.findIndex(p=>p.kind==='text'&&plain(p.q)==='記');
      const leftEdge=Math.min(...texts.map(t=>t.x)),rightEdge=Math.max(...texts.map(t=>t.x+t.w));
      const unit=inner/Math.max(580,rightEdge-leftEdge);
      return sorted.map(({kind,q},i)=>{
        const next=i===sorted.length-2&&/^[０-９0-9]{1,4}$/.test(sorted[i+1].q.text?.trim()||'');
        if(kind==='table')return table(q.t)+W('p',line0);
        if(kind==='pic')return W('p',W('pPr',(next?tag('w:keepNext'):'')+spacing(240,60,'auto')+v('jc','center'))+picture(q));
        if(formal){
          const key=plain(q),title=i===start,mid=key==='記',end=key==='以上';
          const item=/^[0-9０-９]{1,2}[ 　.．、]/.test(q.text.trim());
          const contact=q.y>page.height*.58&&q.x>420;
          const top=i<(start<0?marker:start);
          const align=mid||title?'center':end||top&&q.x>410?'right':q.align;
          const indented=align==='left'&&!top&&!mid&&!end;
          const indent=indented&&q.x-leftEdge>27?Math.min(round(inner*.6),Math.round((q.x-leftEdge)*unit/220)*220):0;
          const first=indented&&i>start&&(marker<0||i<marker)&&!indent&&!item&&q.text.length>21&&!/^[　 ]/.test(q.text)?220:0;
          const after=sorted[i+1]?.q;
          const delta=after?Math.max(0,after.y-q.y-q.h):0;
          const gap=Math.min(405,Math.max(0,round((delta-8)*9)));
          const size=title?14:contact?10.5:11.5;
          const p={...q,align,bold:q.bold||title};
          return paragraph(p,rich(p,size),spacing(340,gap,'atLeast'),{flow:true,title,official:true,next:next||mid||item,
            indent:indent||first?tag('w:ind',{'w:left':indent,'w:firstLine':first}):''});
        }
        const title=q.y<page.height*.18&&q.size>=Math.max(base*1.28,16)&&q.text.length<=100&&q.w>240;
        const size=title?17:Math.max(10,Math.min(14,Math.round(q.size/base*22)/2));
        return paragraph(q,rich(q,size),spacing(270,title?150:70,'auto'),{flow:true,title,next});
      }).join('');
    }
    const section=W('sectPr',tag('w:pgSz',{'w:w':width,'w:h':height,...(wide?{'w:orient':'landscape'}:{})})+
      tag('w:pgMar',{'w:top':margin,'w:right':margin,'w:bottom':margin,'w:left':margin,'w:header':0,'w:footer':0,'w:gutter':0}));
    const body=pages.map(pageContent).join(W('p',line0+W('r',tag('w:br',{'w:type':'page'}))));
    files['word/document.xml']=xml+tag('w:document',{'xmlns:w':w,'xmlns:r':rel,'xmlns:wp':art+'wordprocessingDrawing','xmlns:a':art+'main','xmlns:pic':art+'picture','xmlns:wps':wps},W('body',body+section));
    files['word/_rels/document.xml.rels']=links(rels);
    files['[Content_Types].xml']=xml+tag('Types',{xmlns:pkg+'content-types'},
      [['rels','application/vnd.openxmlformats-package.relationships+xml'],['xml','application/xml'],['png','image/png']].map(([Extension,ContentType])=>tag('Default',{Extension,ContentType})).join('')+
      ['document','styles','settings'].map(name=>tag('Override',{PartName:'/word/'+name+'.xml',ContentType:name==='document'?mime+'.main+xml':'application/vnd.openxmlformats-officedocument.wordprocessingml.'+name+'+xml'})).join(''));
    return zip(files,mime);
  }
  // Recursive whitespace cuts. Prefer full-height columns across a text block,
  // then read each column from the top. Overlapping boxes stay in stable order.
  function wordOrder(items){
    if(items.length<2)return items;
    function split(axis,extent,minGap){
      const a=items.slice().sort((a,b)=>a.q[axis]-b.q[axis]);
      let end=-Infinity,best=minGap,cut=0;
      for(const [i,{q}] of a.entries()){
        const gap=q[axis]-end;
        if(i&&gap>best){best=gap;cut=i;}
        end=Math.max(end,q[axis]+q[extent]);
      }
      return cut?[a.slice(0,cut),a.slice(cut)]:null;
    }
    const parts=split('y','h',24)||split('x','w',15)||split('y','h',0);
    if(parts){
      if(parts[0].concat(parts[1]).every(e=>e.q.vertical)&&Math.max(...parts[0].map(e=>e.q.x+e.q.w))<=Math.min(...parts[1].map(e=>e.q.x)))parts.reverse();
      return parts.flatMap(wordOrder);
    }
    return items.slice().sort((a,b)=>a.q.y-b.q.y||a.q.x-b.q.x);
  }

  function exportSheets(pages,baseName,mode){
    const source=pages.flatMap((p,i)=>(p.sheetTables||p.tables||[]).map((t,j)=>({t,name:pages.length>1?'P'+(i+1)+'_表'+(j+1):'表'+(j+1)})));
    need(source.length,'No tables. Supply a map with at least one table.');
    const sheets=source.map(({t,name})=>{
      const owners=gridOwners(t);
      const rows=t.cells.map((row,r)=>row.map((a,c)=>{
        const o=owners[r][c],first=r===o.r&&c===o.c;
        const value=first?gridRich(t,o).text:'';
        return {value,a:t.cells[o.r][o.c],o,first};
      }));
      return {t,name,rows};
    });
    const blank=sheets.filter(s=>!s.rows.some(row=>row.some(v=>v.value.trim()))).length;
    need(blank<sheets.length,'罫線だけが検出されています。先に画像の文字をAIで読み取るか、表のセルに文字を入力してください。');
    const note=(blank?'（文字のない表 '+blank+' 件を含みます）':'')+(pages.some(p=>!(p.sheetTables||p.tables)?.length)?'（表のないページは除外）':'');
    if(mode==='csv'){
      const csv={};let protectedCount=0;
      const quote=s=>{
        // Force formula-looking input to literal text in spreadsheet clients.
        if(/^[\s\u0000-\u001f\u007f-\u009f\u200b-\u200f\u2060\ufeff]*[=+@\-＝＋＠－]/u.test(s)&&!/^-[0-9]+(?:\.[0-9]+)?%?$/.test(s)){
          s="'"+s;protectedCount++;
        }
        return '"'+s.replaceAll('"','""')+'"';
      };
      sheets.forEach(({name,rows},i)=>{
        csv['table-'+String(i+1).padStart(2,'0')+'.csv']='\ufeff'+rows.map(row=>row.map(x=>quote(x.value)).join(',')).join('\r\n')+'\r\n';
      });
      const many=sheets.length>1;
      return {name:baseName+(many?'-csv.zip':'.csv'),blob:many?zip(csv):new Blob(Object.values(csv),{type:'text/csv;charset=utf-8'}),label:(many?'CSV '+sheets.length+'表（ZIP）':'CSV')+note+(protectedCount?'（数式に見える '+protectedCount+' セルを文字列化）':'')};
    }
    const xml='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
    const root='http://schemas.openxmlformats.org/',rel=root+'officeDocument/2006/relationships',pkg=root+'package/2006/';
    const ss=root+'spreadsheetml/2006/main',type='application/vnd.openxmlformats-officedocument.spreadsheetml.',files={};
    const tag=(k,a={},body=null)=>'<'+k+Object.entries(a).map(([n,v])=>' '+n+'="'+esc(v)+'"').join('')+(body===null?'/>':'>'+body+'</'+k+'>');
    const link=(id,kind,target)=>tag('Relationship',{Id:'rId'+id,Type:rel+'/'+kind,Target:target});
    const links=items=>xml+tag('Relationships',{xmlns:pkg+'relationships'},items.join(''));
    const override=(part,mime)=>tag('Override',{PartName:'/xl/'+part+'.xml',ContentType:type+mime+'+xml'});
    const col=i=>{let s='';for(i++;i;i=Math.floor((i-1)/26))s=String.fromCharCode(65+(i-1)%26)+s;return s;};
    const rgb=(c,d)=>'FF'+(/^#[0-9a-f]{6}$/i.test(c)?c.slice(1).toUpperCase():d);
    const index=(arr,v)=>{let i=arr.indexOf(v);return i>=0?i:arr.push(v)-1;};
    const font=(ink,bold)=>tag('font',{},(bold?'<b/>':'')+'<sz val="11"/>'+tag('color',{rgb:rgb(ink,'17283C')})+'<name val="Yu Gothic"/><family val="2"/>');
    const fonts=[font(null,false)],fills=['none','gray125'].map(v=>tag('fill',{},tag('patternFill',{patternType:v}))),borders=['<border><left/><right/><top/><bottom/><diagonal/></border>'];
    const base={numFmtId:0,fontId:0,fillId:0,borderId:0},styles=[tag('xf',{...base,xfId:0})],formats=[];
    // No general expression parser. Identifiers, dates and ambiguous strings stay literal.
    function parseValue(s,a){
      if(mode==='xlsxText'||a.isHeader)return null;
      const m=/^(-?)(0|[1-9]\d{0,2}(?:,\d{3})+|[1-9]\d*)(?:\.(\d+))?(%?)$/.exec(s);
      if(!m||m[0]!==s)return null;
      const whole=m[2].replaceAll(',',''),fraction=m[3]||'',digits=whole+fraction;
      if(digits.length>15||m[1]&&Number(digits)===0)return null;
      const fmt=(m[2].includes(',')?'#,##0':'0')+(fraction?'.'+'0'.repeat(fraction.length):'')+m[4];
      const numFmtId=fmt==='0'?1:164+index(formats,fmt);
      const shift=fraction.length+(m[4]?2:0),pad=digits.padStart(shift+1,'0');
      return {numFmtId,value:m[1]+(shift?pad.slice(0,-shift)+'.'+pad.slice(-shift):pad)};
    }
    function cellStyle(t,a,num){
      const fontId=index(fonts,font(a.ink,a.bold));
      const fillId=a.fill?index(fills,tag('fill',{},tag('patternFill',{patternType:'solid'},tag('fgColor',{rgb:rgb(a.fill,'FFFFFF')})+'<bgColor indexed="64"/>'))):0;
      const borderId=t.weight?index(borders,tag('border',{},['left','right','top','bottom'].map(k=>tag(k,{style:'thin'},tag('color',{rgb:rgb(t.line,'A7B9CD')}))).join('')+'<diagonal/>')):0;
      const align={horizontal:num&&!a.manualAlign?'right':(['right','center'].includes(a.align)?a.align:'left'),vertical:['top','bottom'].includes(a.valign)?a.valign:'center',wrapText:1};
      return index(styles,tag('xf',{numFmtId:num?.numFmtId||0,fontId,fillId,borderId,xfId:0,applyNumberFormat:1,applyFont:1,applyFill:1,applyBorder:1,applyAlignment:1},tag('alignment',align)));
    }
    const widthOf=s=>Array.from(s).reduce((n,ch)=>n+(ch.codePointAt(0)>255?2:1),0);
    const text=s=>esc(s.replace(/_x[\da-f]{4}_/gi,z=>'_x005F_'+z.slice(1)).replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\r]/g,ch=>'_x'+ch.charCodeAt(0).toString(16).padStart(4,'0')+'_'));
    const names=[],rels=[],types=[];
    sheets.forEach(({name,rows,t},i)=>{
      const n=i+1,part='worksheets/sheet'+n;
      names.push(tag('sheet',{name,sheetId:n,'r:id':'rId'+n}));rels.push(link(n,'worksheet',part+'.xml'));types.push(override(part,'worksheet'));
      const widths=rows[0].map((_,c)=>Math.max(10,Math.min(56,Math.round((t.x[c+1]-t.x[c])/10))));
      for(const row of rows)for(const {first,value,o} of row)if(first){
        need(value.length<=32767,'Excelのセル上限を超えています。'+name+' '+col(o.c)+(o.r+1)+' を分割するかCSVで保存してください。');
        const w=Math.min(60,Math.ceil(Math.max(...value.split('\n').map(widthOf))*1.2+3));
        for(let k=o.c;k<o.c+o.w;k++)widths[k]=Math.max(widths[k],Math.ceil(w/o.w));
      }
      const cols=tag('cols',{},widths.map((width,j)=>tag('col',{min:j+1,max:j+1,width,customWidth:1})).join(''));
      const merges=[];let header=0;
      const data=rows.map((row,r)=>{
        let ht=24;if(r===header&&row.every(x=>x.a.isHeader))header++;
        const cells=row.map(({a,first,o,value},c)=>{
          const ref=col(c)+(r+1),num=parseValue(value,a),attrs={r:ref,s:cellStyle(t,a,num)};
          if(first&&(o.w>1||o.h>1))merges.push(tag('mergeCell',{ref:ref+':'+col(c+o.w-1)+(r+o.h)}));
          if(!first||value==='')return tag('c',attrs);
          const space=widths.slice(c,c+o.w).reduce((v,w)=>v+w,0)-2;
          const lines=value.split('\n').reduce((v,s)=>v+Math.max(1,Math.ceil(widthOf(s)*1.1/space)),0);
          ht=Math.max(ht,Math.min(408,Math.ceil((lines*18+7)/o.h)));
          return num?tag('c',{...attrs,t:'n'},tag('v',{},num.value)):tag('c',{...attrs,t:'inlineStr'},tag('is',{},tag('t',{'xml:space':'preserve'},text(value))));
        }).join('');
        return tag('row',{r:r+1,ht,customHeight:1},cells);
      }).join('');
      const pane=header&&header<rows.length?tag('pane',{ySplit:header,topLeftCell:'A'+(header+1),activePane:'bottomLeft',state:'frozen'}):'';
      files['xl/'+part+'.xml']=xml+tag('worksheet',{xmlns:ss},'<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>'+
        tag('dimension',{ref:'A1:'+col(widths.length-1)+rows.length})+tag('sheetViews',{},tag('sheetView',{workbookViewId:0},pane))+cols+tag('sheetData',{},data)+
        (merges.length?tag('mergeCells',{count:merges.length},merges.join('')):'')+tag('pageSetup',{paperSize:9,orientation:widths.reduce((a,b)=>a+b)>95?'landscape':'portrait',fitToWidth:1,fitToHeight:0}));
    });
    const list=(k,a)=>tag(k,{count:a.length},a.join(''));
    files['xl/styles.xml']=xml+tag('styleSheet',{xmlns:ss},(formats.length?list('numFmts',formats.map((formatCode,i)=>tag('numFmt',{numFmtId:164+i,formatCode}))):'')+
      list('fonts',fonts)+list('fills',fills)+list('borders',borders)+list('cellStyleXfs',[tag('xf',base)])+list('cellXfs',styles)+list('cellStyles',[tag('cellStyle',{name:'Normal',xfId:0,builtinId:0})]));
    files['xl/workbook.xml']=xml+tag('workbook',{xmlns:ss,'xmlns:r':rel},'<bookViews><workbookView activeTab="0"/></bookViews>'+tag('sheets',{},names.join('')));
    files['_rels/.rels']=links([link(1,'officeDocument','xl/workbook.xml')]);files['xl/_rels/workbook.xml.rels']=links([...rels,link(rels.length+1,'styles','styles.xml')]);
    files['[Content_Types].xml']=xml+tag('Types',{xmlns:pkg+'content-types'},tag('Default',{Extension:'rels',ContentType:'application/vnd.openxmlformats-package.relationships+xml'})+tag('Default',{Extension:'xml',ContentType:'application/xml'})+override('workbook','sheet.main')+override('styles','styles')+types.join(''));
    return {name:baseName+'.xlsx',blob:zip(files,type+'sheet'),label:'Excel '+sheets.length+' シート'+note};
  }

  return { primitives,shapeTypes,cyclePath,dashPatterns,styledLines,gridRich,gridLayout,gridParagraphs,gridPadding,gridPages,gridSegments,nativeDeck,nativeWord,exportSheets, presets: Object.keys(shapeTypes), dashes: Object.keys(dashPatterns),
    gridOwners, gridVisit, async write(page, format, options) {
      if (format === 'pptx') return nativeDeck(gridPages([page], 'native'));
      if (format === 'docx') return nativeWord([page], options.fixed === true);
      return exportSheets([page], 'export', options.textOnly && format === 'xlsx' ? 'xlsxText' : format).blob;
    }
  };
});
