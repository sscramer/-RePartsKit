// SPDX-License-Identifier: MIT
// Local, bounded PNG subset for CLI crops. Re-encode only the selected pixels.
// No metadata, trailing bytes or off-crop image content goes into the document.
'use strict';
const {inflateSync,deflateSync,crc32}=require('node:zlib');
const magic=Buffer.from([137,80,78,71,13,10,26,10]);
function check(ok) {
  if(!ok) throw new Error('Expected a valid non-interlaced 8-bit RGB/RGBA PNG without a color key. Convert locally or use the browser.');
}
function chunk(name,bytes) {
  const block=Buffer.alloc(12+bytes.length);
  block.writeUInt32BE(bytes.length);
  block.write(name,4);
  bytes.copy(block,8);
  block.writeUInt32BE(crc32(block.subarray(4,-4)),block.length-4);
  return block;
}
function png(bytes) {
  check(bytes.length>=45&&bytes.length<=64*1024*1024&&bytes.subarray(0,8).equals(magic));
  let end=false,head,pos=8,blocks=[];
  for(let n=0;pos+12<=bytes.length&&!end&&n<50000;n++){
    const len=bytes.readUInt32BE(pos),type=bytes.toString('latin1',pos+4,pos+8);
    check(pos+12+len<=bytes.length&&crc32(bytes.subarray(pos+4,pos+8+len))===bytes.readUInt32BE(pos+8+len));
    const data=bytes.subarray(pos+8,pos+8+len);
    if(!n) {check(type==='IHDR'&&len===13);head=data;}
    else if(type==='IDAT')blocks.push(data);
    else if(type==='IEND'){check(!len);end=true;}
    else check(type==='PLTE'||(/^[a-z]/.test(type)&&!['tRNS','acTL','eXIf'].includes(type)));
    pos+=12+len;
  }
  check(end&&blocks.length);
  const width=head.readUInt32BE(0),height=head.readUInt32BE(4),channels=head[9]===2?3:4;
  check(width&&height&&width<=32768&&height<=32768&&width*height<=4e7);
  check(head[8]===8&&[2,6].includes(head[9])&&!head[10]&&!head[11]&&!head[12]);
  const step=width*channels+1;
  let pixels;
  function unpack(){
    const buf=inflateSync(Buffer.concat(blocks),{maxOutputLength:step*height});
    check(buf.length===step*height);
    for(let base=0;base<buf.length;base+=step){
      const mode=buf[base];check(mode<=4);
      if(!mode)continue;
      for(let k=base+1;k<base+step;k++){
        const left=k>base+channels?buf[k-channels]:0, up=base?buf[k-step]:0, corner=base&&k>base+channels?buf[k-channels-step]:0;
        if(mode===1)buf[k]+=left;
        if(mode===2)buf[k]+=up;
        if(mode===3)buf[k]+=(left+up)>>1;
        if(mode===4){
          const p=left+up-corner,a=Math.abs(p-left),b=Math.abs(p-up),c=Math.abs(p-corner);
          buf[k]+=a<=b&&a<=c?left:b<=c?up:corner;
        }
      }
    }
    return buf;
  }
  return {width,height,crop(x,y,w,h){
    check([x,y,w,h].every(Number.isInteger)&&x>=0&&y>=0&&w>0&&h>0&&x+w<=width&&y+h<=height);
    pixels??=unpack();
    const header=Buffer.from(head),row=1+w*channels;
    header.writeUInt32BE(w,0);header.writeUInt32BE(h,4);
    const raw=Buffer.alloc(h*row);
    for(let j=0;j<h;j++){
      const start=(y+j)*step+1+x*channels;
      pixels.copy(raw,j*row+1,start,start+w*channels);
    }
    return Buffer.concat([magic,chunk('IHDR',header),chunk('IDAT',deflateSync(raw)),chunk('IEND',Buffer.alloc(0))]);
  }};
}
module.exports=png;
