#!/usr/bin/env node
// SPDX-License-Identifier: MIT
'use strict';
const {readFileSync,writeFileSync,statSync}=require('node:fs');
const {parseArgs}=require('node:util');
const {createHash}=require('node:crypto');
const kit=require('./repartskit.js');
const usage=`RePartsKit | Node 22.15+
  node cli.js prompt --image input.png [--format pptx] [--part 2]
  node cli.js inspect page.json [part2.json] [--format xlsx]
  node cli.js convert page.json [part2.json] --out result.pptx [--image input.png]
Options: --fixed (DOCX), --text-only (XLSX), --no-group (PPTX)
Outputs: .pptx, .docx, .xlsx, .csv. Existing files are never overwritten.`;
function read(file,limit){
  const stat=statSync(file);
  if(!stat.isFile()||stat.size>limit)throw new Error('Expected a regular file within the size limit');
  return readFileSync(file);
}
async function main(){
  const {values:v,positionals:[cmd,...files]}=parseArgs({allowPositionals:true,options:{
    image:{type:'string'},format:{type:'string'},part:{type:'string'},out:{type:'string'},
    'no-group':{type:'boolean'},'text-only':{type:'boolean'},fixed:{type:'boolean'},help:{type:'boolean'}
  }});
  if(!cmd||v.help){console.log(usage);return;}
  let image,source;
  if(v.image){
    const bytes=read(v.image,64*1024*1024);
    source=require('./png.js')(bytes);
    image={width:source.width,height:source.height,sha256:createHash('sha256').update(bytes).digest('hex')};
  }
  if(cmd==='prompt'){
    if(!image||files.length)throw new Error(usage);
    console.log(kit.prompt(image,{format:v.format,part:Number(v.part??1)}));return;
  }
  if(!['inspect','convert'].includes(cmd)||!files.length||files.length>128)throw new Error(usage);
  let size=0;
  const map=kit.combine(files.map(file=>{
    const data=read(file,8e6-size);
    size+=data.length;
    return data.toString('utf8');
  }));
  if(image&&(image.width!==map.image.width||image.height!==map.image.height||
      map.image.sha256&&image.sha256!==map.image.sha256))throw new Error('Source image does not match the map');
  const ext=v.out?.split('.').at(-1)?.toLowerCase();
  if(cmd==='convert'&&(!v.out||!v.out.includes('.')||v.format&&v.format!==ext))throw new Error(usage);
  const options={format:v.format||ext||'pptx',fixed:v.fixed,textOnly:v['text-only'],group:!v['no-group'],crop:source?.crop};
  const summary=kit.inspect(map,options);
  if(cmd==='convert'){
    const blob=await kit.convert(map,options);
    writeFileSync(v.out,new Uint8Array(await blob.arrayBuffer()),{flag:'wx',mode:0o600});
  }
  console.log(JSON.stringify(summary));
}
main().catch(e=>{console.error('RePartsKit:',e instanceof SyntaxError?'Malformed JSON. Check commas, quotes and truncation.':e.message);process.exitCode=1;});
