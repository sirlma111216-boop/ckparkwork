'use strict'
const {test}=require('node:test')
const assert=require('node:assert/strict')
const fs=require('node:fs'),vm=require('node:vm')
const mod=name=>fs.readFileSync(require.resolve('../public/'+name+'.js'),'utf8')
const self={},context=vm.createContext({self,Blob,Response,DecompressionStream,TextDecoder,TextEncoder,Uint8Array})
vm.runInContext(mod('forms-package'),context)
vm.runInContext(mod('sheet-pictures'),context)
const {read}=self.SheetPictures
const wb={SheetNames:['문서']}
const png=Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=','base64')
const text=s=>Buffer.from(s)
function archive(body,attributes=''){
  const parts={
    'xl/worksheets/_rels/sheet1.xml.rels':text('<Relationship Id="rId2" Target="../drawings/drawing1.xml"/>'),
    'xl/drawings/drawing1.xml':text('<a:blip r:embed="rId3"/><a:blip r:embed="rId3"/>'),
    'xl/drawings/_rels/drawing1.xml.rels':text('<Relationship Id="rId3" Target="../media/image1.png" '+attributes+'/>'),
    'xl/media/image1.png':body
  }
  const entries=new Map(Object.entries(parts).map(([k,b])=>[k,{body:b,size:b.length,method:0}]))
  context.fake=entries
  return vm.runInContext('OfficePackage.open=()=>({entries:fake});new Uint8Array([80,75])',context)
}
test('embedded raster is local, deduplicated and byte-preserving',async()=>{
  const pics=await read(archive(png),wb)
  assert.equal(pics.length,1)
  assert.equal(pics[0].sheet,'문서')
  assert.equal(pics[0].blob.type,'image/png')
  assert.deepEqual(Buffer.from(await pics[0].blob.arrayBuffer()),png)
})
test('hidden sheets, oversized images, external links and spoofed images are excluded',async()=>{
  const huge=Buffer.from(png)
  huge.writeUInt32BE(65536,16)
  assert.equal((await read(archive(huge),wb)).length,0)
  assert.equal((await read(archive(png,'TargetMode="External"'),wb)).length,0)
  assert.equal((await read(archive(png),{...wb,Workbook:{Sheets:[{Hidden:1}]}})).length,0)
  assert.equal((await read(archive(text('<svg onload="bad()"/>')),wb)).length,0)
})
function rec(id,body,office=false){
  const head=Buffer.alloc(office?8:4)
  head.writeUInt16LE(id,office?2:0)
  if(office)head.writeUInt32LE(body.length,4)
  else head.writeUInt16LE(body.length,2)
  return Buffer.concat([head,body])
}
test('BIFF drawing group and continuation are joined without scanning unrelated bytes',async()=>{
  const blip=rec(0xf01e,Buffer.concat([Buffer.alloc(17),png]),true)
  const bse=rec(0xf007,Buffer.concat([Buffer.alloc(36),blip]),true)
  const group=rec(0xf000,rec(0xf001,bse,true),true)
  const stream=Buffer.concat([rec(0xeb,group.subarray(0,77)),rec(0x3c,group.subarray(77)),
    rec(0x809,Buffer.from([0,6,16,0])),rec(0xec,Buffer.alloc(8)),rec(0x123,png)])
  context.XLSX={CFB:{read:()=>({}),find:()=>({content:Array.from(stream)})}}
  const photos=await read(Buffer.from([0xd0,0xcf]),wb)
  assert.equal(photos.length,1)
  assert.deepEqual(Buffer.from(await photos[0].blob.arrayBuffer()),png)
  stream.writeUInt32LE(0xffffffff,8)
  assert.equal((await read(Buffer.from([0xd0,0xcf]),wb)).length,0)
})
