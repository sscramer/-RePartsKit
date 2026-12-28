#!/usr/bin/env node
// SPDX-License-Identifier: MIT
'use strict';
const {readFileSync,writeFileSync,statSync}=require('node:fs');
const {parseArgs}=require('node:util');
const kit=require('./repartskit.js');
const usage=`RePartsKit | Node 22.15+
  node cli.js prompt --image input.png [--format pptx] [--part 2]
  node cli.js inspect page.json [part2.json] [--format xlsx]
  node cli.js convert page.json [part2.json] --out result.pptx [--image input.png]
Options: --fixed (DOCX), --text-only (XLSX), --no-group (PPTX)
  --margin 0|15|30|50|100|full (full embeds the whole source for recropping)
  --keep-pixels (disable caption cleanup in picture crops)
  --uniform --compat --local-paint --compact-labels --frames --cards
  --artwork x,y,width,height (PPTX, repeatable) --detect-table lines|text
  --level light|standard|high --tokens 2500 --language mix|ja
Outputs: .pptx, .docx, .xlsx, .csv. Existing files are never overwritten.`;
function read(file,limit){
  const stat=statSync(file);
  if(!stat.isFile()||stat.size>limit)throw new Error('Expected a regular file within the size limit');
  return readFileSync(file);
}
async function main(){
  const {values:v,positionals:[cmd,...files]}=parseArgs({allowPositionals:true,options:{
    ...Object.fromEntries(['keep-pixels','uniform','compat','local-paint','compact-labels','cards','frames'].map(k=>[k,{type:'boolean'}])),
    ...Object.fromEntries(['margin','detect-table','level','tokens','language'].map(k=>[k,{type:'string'}])),
    artwork:{type:'string',multiple:true},image:{type:'string'},format:{type:'string'},part:{type:'string'},out:{type:'string'},
    'no-group':{type:'boolean'},'text-only':{type:'boolean'},fixed:{type:'boolean'},help:{type:'boolean'}
  }});
  if(!cmd||v.help){console.log(usage);return;}
  const image=v.image?read(v.image,64*1024*1024):undefined;
  const settings={uniform:v.uniform,level:v.level,language:v.language,tokens:v.tokens?Number(v.tokens):undefined};
  if(cmd==='prompt'&&!files.length){
    if(!image)throw new Error(usage);
    console.log(kit.prompt(await kit.imageInfo(image),{...settings,format:v.format,part:Number(v.part??1)}));return;
  }
  if(!['inspect','convert'].includes(cmd)||!files.length||files.length>128)throw new Error(usage);
  let size=0;
  const map=kit.combine(files.map(file=>{
    const data=read(file,8e6-size);
    size+=data.length;
    return data.toString('utf8');
  }));
  const ext=v.out?.split('.').at(-1)?.toLowerCase();
  if(cmd==='convert'&&(!v.out||!v.out.includes('.')||v.format&&v.format!==ext))throw new Error(usage);
  const options={...settings,image,format:v.format||ext||'pptx',fixed:v.fixed,textOnly:v['text-only'],group:!v['no-group'],
    artwork:v.artwork?.map(rect=>rect.split(',').map(Number)),compat:v.compat,localPaint:v['local-paint'],
    cleanCaptions:!v['keep-pixels'],compactLabels:v['compact-labels'],cards:v.cards,frames:v.frames,margin:v.margin,detectTable:v['detect-table']};
  if(!image&&(v['keep-pixels']||v.artwork||v.margin||v.uniform||v.compat||v['local-paint']||v['compact-labels']||v.cards||v.frames||v['detect-table']))
    throw Error('Source analysis options require --image');
  if(image&&cmd==='inspect'){
    const info=await kit.imageInfo(image);
    if(info.width!==map.image.width||info.height!==map.image.height||map.image.sha256&&info.sha256!==map.image.sha256)
      throw Error('Source image does not match the map');
  }
  let summary=kit.inspect(map,options);
  if(cmd==='convert'){
    const result=image?await kit.render(map,options):{blob:await kit.convert(map,options)};
    const {blob}=result;
    if(result.summary)summary={image:map.image,...result.summary,warnings:result.warnings};
    writeFileSync(v.out,new Uint8Array(await blob.arrayBuffer()),{flag:'wx',mode:0o600});
  }
  console.log(JSON.stringify(summary));
}
main().catch(e=>{console.error('RePartsKit:',e instanceof SyntaxError?'Malformed JSON. Check commas, quotes and truncation.':e.message);process.exitCode=1;});
