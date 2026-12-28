'use strict';
const test=require('node:test'),assert=require('node:assert/strict'),fs=require('node:fs');
const path=require('node:path'),{inflateRawSync}=require('node:zlib');
const {execFileSync}=require('node:child_process');
const kit=require('..'),sample=require('../examples/workshop.json'),png=require('../skills/repartskit/scripts/png');
const image=fs.readFileSync(path.join(__dirname,'../examples/workshop.png'));
const page=(regions,tables=[])=>({...sample,regions,tables});
const table={x:[0,100,200],y:[0,40,80],cells:[['ID','Cost'],['0012','42.50']],header:1};
async function parts(blob) {
  const b=Buffer.from(await blob.arrayBuffer()), files={};
  let pos=0;
  while(b.readUInt32LE(pos)===0x04034b50){
    const size=b.readUInt32LE(pos+18),n=b.readUInt16LE(pos+26);
    const name=b.toString('utf8',pos+30,pos+30+n);
    const start=pos+30+n+b.readUInt16LE(pos+28);
    const body=b.subarray(start,start+size);
    files[name]=b.readUInt16LE(pos+8)===8?inflateRawSync(body):body;
    pos=start+size;
  }
  assert.equal(b.readUInt32LE(pos),0x02014b50);
  for(const [key,data] of Object.entries(files))if(key.endsWith('.xml')){
    assert.doesNotMatch(data.toString(),/="(?:NaN|undefined|Infinity)"/,key);
  }
  return files;
}
async function slide(map,opts) {
  const files=await parts(await kit.convert(map,opts));
  return files['ppt/slides/slide1.xml'].toString();
}
test('sample produces editable shapes, labels and cells',async()=>{
  const xml=await slide(sample);
  for(const token of ['p:grpSp>','<a:tbl>','Community workshop','<a:t>Bookings','prst="rightArrow"'])assert.ok(xml.includes(token));
  assert.doesNotMatch(xml,/<p:pic>/);
  assert.doesNotMatch(await slide(sample,{group:false}),/<p:grpSp>/);
});
test('all presets and fixed layout Word',async()=>{
  const map=page(kit.presets.map((k,i)=>[(i%10)*90,Math.floor(i/10)*80,70,60,'','[shape:'+k+'] fill=#44BBFF line=#1256BE dash=dash']));
  assert.match(await slide(map),/<a:custGeom>/);
  const doc=await parts(await kit.convert(map,{format:'docx',fixed:true}));
  assert.match(doc['word/document.xml'].toString(),/w:drawing/);
});
test('partial colors, rich paragraphs, vertical writing, XML escaping',async()=>{
  const map=page([[0,0,500,160,'資料 & <件名>\n本文','#444444',{spans:[[0,2,'#CC0000',true]],lines:[{size:24,align:'center'},{size:14,align:'left'}]}],[580,0,50,420,'分類','縦書き']]);
  const xml=await slide(map);
  for(const s of ['&amp; &lt;件名&gt;','CC0000','sz="2400"','sz="1400"','algn="ctr"','vert="eaVert"'])assert.ok(xml.includes(s),s);
});
test('table duplicates are matched by cell and exact text',async()=>{
  const map=page([[8,4,80,30,'ID','#000000'],[8,120,80,30,'ID','#000000'],[8,80,80,30,'IDs','#000000']],[table]);
  assert.equal((await slide(map)).match(/<a:t>ID<\/a:t>/g).length,2);
  assert.equal(kit.inspect(map).texts,2);
});
test('Word flow preserves lines and merged table',async()=>{
  const doc=await parts(await kit.convert(page([[10,130,250,90,'会議\n案内','太字']],[{...table,merge:[[0,0,1,2]]}]),{format:'docx'}));
  assert.match(doc['word/document.xml'].toString(),/w:gridSpan/);
  assert.match(doc['word/document.xml'].toString(),/会議.*w:br.*案内/);
});
test('XLSX keeps identifiers, parses numbers and never creates formulas',async()=>{
  const map=page([],[table,{...table,cells:[['ID','value'],['X','=2+3']]}]);
  const xml=await parts(await kit.convert(map,{format:'xlsx'}));
  assert.match(xml['xl/worksheets/sheet1.xml'].toString(),/0012.*<v>42.50<\/v>/);
  assert.doesNotMatch(xml['xl/worksheets/sheet2.xml'].toString(),/<f[ >]/);
  const plain=await parts(await kit.convert(map,{format:'xlsx',textOnly:true}));
  assert.doesNotMatch(plain['xl/worksheets/sheet1.xml'].toString(),/<v>/);
  await assert.rejects(kit.convert(map,{format:'csv'}),/one table/);
});
test('CSV guards formulas, quotes, commas and literal line breaks',async()=>{
  const blob=await kit.convert(page([],[{...table,cells:[['=5','@cmd'],['a,b','a"\nb']]}]),{format:'csv'});
  assert.equal(await blob.text(),'"\'=5","\'@cmd"\r\n"a,b","a""\nb"\r\n');
});
test('validate continuation order, completeness and source',async()=>{
  const first={...sample,more:true,tables:[]},last={...sample,part:2,regions:[]};
  assert.deepEqual(kit.combine([first,last]),sample);
  assert.throws(()=>kit.combine([first,first]),/part/);
  assert.throws(()=>kit.combine([first,{...last,image:{width:960,height:540}}]),/Different/);
  await assert.rejects(kit.convert(first),/Incomplete/);
  assert.match(kit.prompt(sample.image,{part:2}),/"part":2/);
});
test('malformed or ambiguous input stops before export',async()=>{
  for(const m of [page([]),page([[0,0,2,4,'','[shape:noSuchShape]']]),page([[0,0,9999,2,'a']]),
    page([],[{...table,merge:[[0,0,2,1],[0,0,1,2]]}]),page([],[{...table,x:[0,10,5]}]),
    page([[0,0,120,60,'test','',{spans:[[3,2,'#000000']]}]])])
    await assert.rejects(kit.convert(m));
});
test('visual regions store the selected rectangle alone',async()=>{
  const map=page([[18,10,74,52,'','[visual]']]);
  await assert.rejects(kit.convert(map),/source image/);
  const files=await parts(await kit.convert(map,{crop:png(image).crop}));
  const media=Object.keys(files).filter(f=>f.startsWith('ppt/media/'));
  assert.equal(media.length,1);
  const crop=png(files[media[0]]);
  assert.deepEqual([crop.width,crop.height],[74,52]);
  assert.throws(()=>png(image.subarray(0,56)));
});
test('portable CLI verifies image digest and refuses overwrite',()=>{
  const tmp=fs.mkdtempSync(path.join(require('node:os').tmpdir(),'repartskit-'));
  const cli=(...args)=>execFileSync(process.execPath,['skills/repartskit/scripts/cli.js',...args],{cwd:path.join(__dirname,'..'),stdio:'pipe'}).toString();
  try{
    const output=path.join(tmp,'test.pptx'), map=path.join(tmp,'map.json');
    const prompt=cli('prompt','--image','examples/workshop.png');
    assert.ok(prompt.includes(sample.image.sha256));
    const args=['convert',map,'--image','examples/workshop.png','--out',output];
    fs.writeFileSync(map,JSON.stringify({...sample,image:{...sample.image,sha256:'0'.repeat(64)}}));
    assert.throws(()=>cli(...args),/does not match/);
    fs.writeFileSync(map,JSON.stringify(sample));
    cli(...args);
    assert.throws(()=>cli(...args),/EEXIST/);
  }finally{fs.rmSync(tmp,{recursive:true,force:true});}
});

test('image-based conversion binds bytes and rejects an unrelated map',async()=>{
  assert.deepEqual(await kit.imageInfo(image),sample.image);
  await assert.rejects(kit.convert({...sample,image:{...sample.image,width:961}},{image}),/does not match/);
  await assert.rejects(kit.render(sample,{image:Buffer.from('<svg/>')}),/PNG/);
  const out=await kit.render(sample,{image});
  assert.deepEqual(out.summary,{texts:6,shapes:6,visuals:0,tables:1});
  const xml=(await parts(out.blob))['ppt/slides/slide1.xml'].toString();
  assert.match(xml,/<a:tbl>/);
  assert.match(xml,/rightArrow/);
});
test('mixed paragraph styles and object rows work with source pixels',async()=>{
  const m=page([[40,150,480,100,'Title\nBody','#222222',[['Body','#DD0066',1,true]],{p:[[36,'center',110],[21,'left',100]]}],
    {id:'r2',bbox:[600,150,250,80],observed_text:'Title',status:'legible',style:'#000000 bold'}]);
  const xml=await slide(m,{image});
  assert.equal(xml.match(/<a:t>Title<\/a:t>/g)?.length,2);
  assert.match(xml,/algn="ctr"/);assert.match(xml,/algn="l"/);
  assert.match(xml,/DD0066/);
});
test('artwork protects a title without repeating its text or hiding adjacent labels',async()=>{
  const xml=await slide(sample,{image,artwork:[[48,54,830,56]],uniform:true,localPaint:true,compat:true});
  assert.match(xml,/<p:pic>/);
  assert.doesNotMatch(xml,/Community workshop/);
  assert.match(xml,/Register/);
  await assert.rejects(kit.convert(sample,{image,artwork:[[48,54,200,56]]}));
});
test('source-backed crop retention is explicit',async()=>{
  const m=page([[30,30,110,72,'','[visual]']]);
  for(const [margin,w,h] of [[0,110,72],['full',960,540]]){
    const files=await parts(await kit.convert(m,{image,margin}));
    const media=Object.keys(files).filter(k=>k.startsWith('ppt/media/'));
    assert.ok(media.some(k=>files[k].readUInt32BE(16)===w&&files[k].readUInt32BE(20)===h));
  }
});
test('ordered parts preserve table rows, duplicate labels in separate cells and source validation',async()=>{
  const first={...page([],[{id:'T1',x:[48,432,682],y:[274,320],cells:[['ID','ID']]}]),more:true};
  const next={...page([],[{id:'T1',x:[48,432,682],y:[320,366],start:1,cells:[['007','42']]}]),part:2};
  const p=kit.prompt(sample.image,{format:'xlsx',part:2,prior:[first]});
  assert.doesNotMatch(p,/undefined/);
  const files=await parts(await kit.convert([first,next],{image,format:'xlsx'}));
  const xml=files['xl/worksheets/sheet1.xml'].toString();
  assert.equal(xml.match(/>ID</g)?.length,2);
  assert.match(xml,/007/);assert.match(xml,/<v>42<\/v>/);
});
