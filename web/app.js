// SPDX-License-Identifier: MIT
'use strict';
const $=id=>document.getElementById(id);
const kit=window.RePartsKit;
let source=null,parts=[],en=false,serial=0;
const tr=(ja,english)=>en?english:ja;
const say=(s,error=false)=>{$('status').textContent=s;$('status').classList.toggle('error',error);};
function update(){
  const format=$('format').value;
  $('option').hidden=format==='csv';
  $('flagText').textContent=({
    pptx:tr('図形と文字をグループ化','Group shapes and labels'),
    docx:tr('配置を優先する','Prefer fixed layout'),
    xlsx:tr('数値も文字列として保存','Keep numbers as text')
  })[format]||'';
  $('part').textContent=source?'Part '+(parts.length+1):'';
  $('prompt').value=source?kit.prompt(source,{format,part:parts.length+1}):'';
  $('copy').disabled=!source;
  $('save').disabled=!source;
  $('format').disabled=!!parts.length;
}
function reset(){
  serial++;
  source=null;parts=[];
  $('file').value=$('json').value=$('meta').textContent='';
  $('preview').hidden=true;
  $('preview').removeAttribute('src');
  $('invite').hidden=false;
  $('details').open=false;say('');update();
}
function display(image,src,name){
  source=image;
  $('preview').src=src;
  $('preview').hidden=false;
  $('invite').hidden=true;
  $('meta').textContent=name+' · '+image.width+' × '+image.height+' px';
  update();
}
async function openFile(file){
  if(!file)return;
  reset();const id=serial;
  try{
    if(!['image/png','image/jpeg','image/webp'].includes(file.type)||file.size>64*1024*1024)throw Error(tr('64 MB以内の対応画像を選択してください。','Choose a supported image up to 64 MB.'));
    const bytes=await file.arrayBuffer();
    const digest=await crypto.subtle.digest('SHA-256',bytes);
    const sha256=Array.from(new Uint8Array(digest),x=>x.toString(16).padStart(2,'0')).join('');
    const src=await new Promise((resolve,reject)=>{
      const r=new FileReader();r.onload=()=>resolve(r.result);r.onerror=()=>reject(r.error);r.readAsDataURL(file);
    });
    const image=new Image();image.src=src;await image.decode();
    if(id!==serial)return;
    const meta={width:image.naturalWidth,height:image.naturalHeight,sha256};
    kit.prompt(meta);display(meta,src,file.name);
  }catch(e){if(id===serial)say(e.message,true);}
}
async function crop(x,y,w,h){
  const image=$('preview');await image.decode();
  const c=document.createElement('canvas');c.width=w;c.height=h;
  c.getContext('2d').drawImage(image,x,y,w,h,0,0,w,h);
  const blob=await new Promise(resolve=>c.toBlob(resolve,'image/png'));
  return new Uint8Array(await blob.arrayBuffer());
}
$('save').onclick=async()=>{
  const id=serial;
  $('save').disabled=true;
  try {
    const next=kit.parse($('json').value);
    if(source.width!==next.image.width||source.height!==next.image.height||source.sha256!==next.image.sha256)
      throw Error(tr('画像の寸法または識別情報が一致しません。','Dimensions or hash do not match the selected image.'));
    const all=kit.combine([...parts,next]);
    if(all.more){
      kit.inspect({...all,more:false},{format:$('format').value});
      if(next.part>=128)throw Error('Part limit exceeded');
      parts.push(next);$('json').value='';update();
      say(tr('続きがあります。次の指示文を同じ会話に送ってください。','Copy the next prompt to the same conversation.'));return;
    }
    const format=$('format').value,flag=$('flag').checked;
    const opts={format,crop,group:flag,fixed:flag,textOnly:flag};
    const summary=kit.inspect(all,opts);
    const blob=await kit.convert(all,opts);
    if(id!==serial)return;
    const a=document.createElement('a');a.href=URL.createObjectURL(blob);
    a.download='RePartsKit.'+format;a.click();setTimeout(()=>URL.revokeObjectURL(a.href),30000);
    say(tr('保存ファイルを作成しました。','File created. ')+tr('読取内容','Map')+' · '+[summary.texts,summary.shapes,summary.visuals,summary.tables].map((n,i)=>[tr('文字','Text'),tr('図形','Shapes'),tr('図版','Images'),tr('表','Tables')][i]+' '+n).join(' / '));
    if(parts.length){parts=[];$('json').value=JSON.stringify(all);update();}
  }catch(e){if(id===serial)say(e.message,true);}
  finally{if(id===serial)$('save').disabled=false;}
};
$('copy').onclick=async()=>{
  try{
    await navigator.clipboard.writeText($('prompt').value);
    say(tr('指示文をコピーしました。','Prompt copied.'));
  }catch{
    $('details').open=true;$('prompt').select();say(tr('選択した指示文をコピーしてください。','Copy the selected prompt.'));
  }
};
$('file').onchange=e=>openFile(e.target.files[0]);
$('drop').ondragover=e=>e.preventDefault();
$('drop').ondrop=e=>{e.preventDefault();openFile(e.dataTransfer.files[0]);};
$('format').onchange=()=>{$('flag').checked=$('format').value==='pptx';say('');update();};
$('reset').onclick=reset;
$('sample').onclick=()=>{
  reset();
  display(workshop.image,'examples/workshop.png','Workshop');
  $('json').value=JSON.stringify(workshop,null,2);
  say(tr('見本の回答を入力しました。そのまま保存できます。','Sample map loaded. Save to test without an AI.'));
};
for(const el of document.querySelectorAll('[data-en]'))el.dataset.ja=el.textContent;
$('lang').onclick=()=>{
  en=!en;document.documentElement.lang=en?'en':'ja';
  $('lang').textContent=en?'日本語':'English';
  for(const el of document.querySelectorAll('[data-en]'))el.textContent=en?el.dataset.en:el.dataset.ja;
  say('');update();
};
if(!navigator.language.startsWith('ja'))$('lang').click();
$('format').onchange();
