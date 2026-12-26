// Synthetic workbooks only. No access to the linked folder or disk writer.
'use strict'
const {test}=require('node:test')
const assert=require('node:assert/strict')
const fs=require('node:fs'),path=require('node:path'),vm=require('node:vm')
const XLSX=require('../public/vendor/xlsx.full.min.js')
const worker={self:{},XLSX,Blob,importScripts(){}}
vm.runInNewContext(fs.readFileSync(path.join(__dirname,'../public/forms-xls.js'),'utf8'),worker)
const boxes=['□','☑']
const read=buf=>XLSX.read(buf,{type:'buffer',cellStyles:true,cellNF:true})
const stream=buf=>XLSX.CFB.find(XLSX.CFB.read(buf,{type:'buffer'}),'/Workbook')
async function write(buf,edits){
  const blob=await worker.writeLegacy(new Blob([buf]),edits)
  return Buffer.from(await blob.arrayBuffer())
}
function fixture(both=true){
  const wb=XLSX.utils.book_new()
  for(let i=0;i<4;i++){
    const rows=Array.from({length:100},(_,r)=>[
      r+0.5,'일정 '+(i*100+r),...Array.from({length:12},(_,c)=>({
        t:'s',v:both&&i===3&&(r+c)%2?'☑':'□',z:c%2?'@':'General'
      }))
    ])
    rows.push(['□ 설명'])
    const ws=XLSX.utils.aoa_to_sheet(rows)
    ws['!merges']=[XLSX.utils.decode_range('A101:C101')]
    XLSX.utils.book_append_sheet(wb,ws,'시트'+i)
  }
  XLSX.utils.book_set_sheet_visibility(wb,'시트3',1)
  // The bundled XLS writer normally emits only a formula's cached value.
  // Give A1 on the last sheet an actual BIFF8 FORMULA record (=7).
  const cfb=XLSX.CFB.read(XLSX.write(wb,{type:'buffer',bookType:'xls',bookSST:true}),{type:'buffer'})
  const w=XLSX.CFB.find(cfb,'/Workbook'),b=Buffer.from(w.content)
  let target
  for(let p=0;p+4<=b.length;p+=4+b.readUInt16LE(p+2)){
    if(b.readUInt16LE(p)===0x203&&b.readUInt32LE(p+4)===0)target=p
  }
  assert.ok(target)
  const formula=Buffer.alloc(29)
  formula.writeUInt16LE(6,0)
  formula.writeUInt16LE(25,2)
  b.copy(formula,4,target+4,target+10)
  formula.writeDoubleLE(7,10)
  formula.writeUInt16LE(3,24)
  formula[26]=0x1e
  formula.writeUInt16LE(7,27)
  w.content=Buffer.concat([b.subarray(0,target),formula,b.subarray(target+18)])
  w.size=w.content.length
  return Buffer.from(XLSX.CFB.write(cfb,{type:'buffer',fileType:'cfb'}))
}
function editsFor(wb){
  return wb.SheetNames.flatMap(sheet=>Object.entries(wb.Sheets[sheet])
    .filter(([,cell])=>boxes.includes(cell.v))
    .map(([addr,cell])=>({sheet,addr,raw:cell.v==='□'?'☑':'□'})))
}
// Deliberately move a Workbook sector to the end of its own chain. A linear
// offset computed from the stream start must never work for this fixture.
function fragment(buf){
  const w=stream(buf),size=512
  assert.equal(buf.readUInt16LE(30),9)
  const first=w.start,at=id=>(buf.readUInt32LE(76+4*Math.floor(id/128))+1)*size+4*(id%128)
  const ids=[]
  for(let n=first;n!==0xfffffffe;n=buf.readUInt32LE(at(n)))ids.push(n)
  const a=ids[1],b=ids.at(-2),sector=id=>buf.subarray((id+1)*size,(id+2)*size)
  const temp=Buffer.from(sector(a))
  sector(b).copy(sector(a))
  temp.copy(sector(b))
  ids[1]=b
  ids[ids.length-2]=a
  ids.forEach((id,i)=>buf.writeUInt32LE(ids[i+1]??0xfffffffe,at(id)))
  assert.deepEqual(Buffer.from(stream(buf).content),Buffer.from(w.content))
}
test('only existing checkbox indices change across sheets, including fragmented OLE storage',async()=>{
  const before=fixture()
  fragment(before)
  const wb=read(before),edits=editsFor(wb)
  assert.equal(edits.length,4800)
  const after=await write(before,edits),next=read(after)
  assert.equal(after.length,before.length)
  assert.deepEqual(next.Workbook,wb.Workbook)
  assert.deepEqual(next.Strings,wb.Strings)
  assert.equal(wb.Workbook.Sheets[3].Hidden,1)
  assert.equal(wb.Sheets['시트3'].A1.f,'7')
  assert.ok(wb.Strings.findIndex(s=>s.t==='☑')>255)
  for(const sheet of wb.SheetNames){
    for(const [addr,cell] of Object.entries(wb.Sheets[sheet])){
      const out=next.Sheets[sheet][addr]
      if(boxes.includes(cell.v)){
        assert.notEqual(out.v,cell.v)
        assert.equal(out.z,cell.z)
      }else assert.deepEqual(out,cell)
    }
  }
  // Each switch changes exactly two bytes of its four-byte SST index.
  assert.equal(before.reduce((n,x,i)=>n+(x!==after[i]),0),edits.length*2)
  assert.deepEqual(await write(after,editsFor(next)),before)
})
test('a missing box symbol is added once, then reused indefinitely',async()=>{
  const before=fixture(false),wb=read(before)
  const first=await write(before,editsFor(wb).slice(0,400))
  const next=read(first)
  assert.equal(next.Strings.length,wb.Strings.length+1)
  assert.equal(next.Strings.filter(s=>s.t==='☑').length,1)
  const second=await write(first,editsFor(next))
  assert.equal(second.length,first.length)
  assert.deepEqual(await write(second,editsFor(read(second))),first)
})
test('reject non-box values, legends, absent cells, and ambiguous edits atomically',async()=>{
  const before=fixture()
  const edit={sheet:'시트0',addr:'C1',raw:'☑'}
  await assert.rejects(write(before,[{...edit,sheet:'시트3',addr:'A1'}]),/position/)
  for(const addr of ['A1','B1','A101','Z999','C1']){
    await assert.rejects(write(before,[edit,{...edit,addr}]),/unsupported|position/)
  }
  assert.deepEqual(await write(before,[]),before)
  assert.deepEqual(await write(before,[{...edit,raw:'□'}]),before)
})
