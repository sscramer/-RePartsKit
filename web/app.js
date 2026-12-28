// SPDX-License-Identifier: MIT
'use strict';
const $=id=>document.getElementById(id);
const kit=window.RePartsKit;
let pixels=null,source=null,parts=[],en=false,serial=0;
const tr=(ja,english)=>en?english:ja;
const say=(s,error=false)=>{$('status').textContent=s;$('status').classList.toggle('error',error);};
for(const n of [500,750,1000,1500,2000,2500,3000,3500,4000,4500])$('tokens').add(new Option(n,n,n===2500,n===2500));
function settings(){
  const slides=$('format').value==='pptx';
  return {level:$('level').value,language:$('language').value,tokens:Number($('tokens').value),
    uniform:slides&&$('uniform').checked,compat:slides&&$('compat').checked,localPaint:slides&&$('localPaint').checked,
    frames:slides&&$('frames').checked,cards:slides&&$('cards').checked,detectTable:$('tables').value,
    cleanCaptions:$('clean').checked,margin:$('full').checked?'full':0,artwork:slides&&$('artwork').value.trim()?$('artwork').value.trim().split(/\n+/).map(s=>s.split(',').map(Number)):[]};
}
function update(){
  const format=$('format').value;
  $('slides').hidden=format!=='pptx';
  $('cleanlabel').hidden=$('croplabel').hidden=!['pptx','docx'].includes(format);
  $('option').hidden=format==='csv';
  $('flagText').textContent=({
    pptx:tr('図形と文字をグループ化','Group shapes and labels'),
    docx:tr('配置を優先する','Prefer fixed layout'),
    xlsx:tr('数値も文字列として保存','Keep numbers as text')
  })[format]||'';
  $('part').textContent=source?'Part '+(parts.length+1):'';
  $('prompt').value=source?kit.prompt(source,{...settings(),format,prior:parts,part:parts.length+1}):'';
  $('copy').disabled=!source;
  $('save').disabled=!source;
  $('format').disabled=!!parts.length;
}
function reset(){
  serial++;
  pixels=null;source=null;parts=[];$('artwork').value='';$('full').checked=false;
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
    kit.prompt(meta);pixels=file;display(meta,src,file.name);
  }catch(e){if(id===serial)say(e.message,true);}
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
      kit.inspect({...all,more:false},{image:pixels,format:$('format').value});
      if(next.part>=128)throw Error('Part limit exceeded');
      parts.push(next);$('json').value='';update();
      say(tr('続きがあります。次の指示文を同じ会話に送ってください。','Copy the next prompt to the same conversation.'));return;
    }
    const format=$('format').value,flag=$('flag').checked;
    const opts={...settings(),format,image:pixels,group:flag,fixed:flag,textOnly:flag};
    const {summary,blob}=await kit.render(all,opts);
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
for(const id of ['level','language','tokens','uniform'])$(id).onchange=update;
$('reset').onclick=reset;
$('sample').onclick=()=>{
  reset();
  pixels=Uint8Array.from(atob(workshopPixels),c=>c.charCodeAt(0));
  display(workshop.image,'data:image/png;base64,'+workshopPixels,'Workshop');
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
