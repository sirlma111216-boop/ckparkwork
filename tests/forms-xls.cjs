// Synthetic BIFF8 workbooks only. Run with node --test tests/forms-xls.cjs.
'use strict'
const {test}=require('node:test')
const assert=require('node:assert/strict')
const fs=require('node:fs'),path=require('node:path'),vm=require('node:vm')
const XLSX=require('../public/vendor/xlsx.full.min.js')
const worker={self:{},XLSX,Blob,importScripts(){}}
vm.runInNewContext(fs.readFileSync(path.join(__dirname,'../public/forms-xls.js'),'utf8'),worker)

function records(buf){
  const result=[]
  for(let p=0;p+4<=buf.length;){
    const t=buf.readUInt16LE(p),n=buf.readUInt16LE(p+2)
    if(!t&&!n)break
    result.push({t,p,b:buf.subarray(p,p+4+n)})
    p+=n+4
  }
  return result
}
function record(t,size){
  const b=Buffer.alloc(size+4)
  b.writeUInt16LE(t,0)
  b.writeUInt16LE(size,2)
  return b
}
function extract(buf){
  const cfb=XLSX.CFB.read(buf,{type:'buffer'})
  const stream=XLSX.CFB.find(cfb,'/Workbook')
  return {cfb,stream,all:records(Buffer.from(stream.content))}
}

// SheetJS's small BIFF8 writer omits optional indexes. Insert two real row
// blocks in one worksheet and another block in a second sheet, with explicit
// XF pointers in only the second INDEX. Only the first INDEX is damaged.
function fixture(fault='stale'){
  const book=XLSX.utils.book_new()
  XLSX.utils.book_append_sheet(book,XLSX.utils.aoa_to_sheet(Array.from({length:33},(_,i)=>[i?i:'시작'])),'First')
  XLSX.utils.book_append_sheet(book,XLSX.utils.aoa_to_sheet([[15],[25]]),'Second')
  const {cfb,stream,all}=extract(XLSX.write(book,{bookType:'xls',bookSST:true,type:'buffer'}))
  const bounds=all.filter(x=>x.t===0x85)
  const chunks=[]
  let length=0
  function emit(b){chunks.push(b);length+=b.length}
  for(const r of all){
    if(r.p===bounds[0].b.readUInt32LE(4))break
    emit(r.b)
  }
  for(const [index,bound] of bounds.entries()){
    const start=all.findIndex(x=>x.p===bound.b.readUInt32LE(4))
    const sheet=all.slice(start,all.findIndex((x,i)=>i>start&&x.t===0x0a)+1)
    bound.b.writeUInt32LE(length,4)
    emit(sheet[0].b)
    const cells=sheet.filter(r=>[0x203,0xfd].includes(r.t))
    const blocks=Math.ceil(cells.length/32)
    const idx=record(0x20b,16+4*blocks)
    idx.writeUInt32LE(cells.length,12)
    emit(idx)
    for(const r of sheet.slice(1,sheet.indexOf(cells[0]))){
      if(index&&r.t===0x200){
        idx.writeUInt32LE(length,16)
        const width=record(0x55,2)
        width.writeUInt16LE(8,4)
        emit(width)
      }
      emit(r.b)
    }
    for(let j=0;j<blocks;j++){
      const group=cells.slice(j*32,(j+1)*32)
      const first=length
      for(const r of group){
        const row=record(0x208,16)
        row.writeUInt16LE(r.b.readUInt16LE(4),4)
        row.writeUInt16LE(1,8)
        row.writeUInt16LE(255,10)
        emit(row)
      }
      const db=record(0xd7,4+group.length*2)
      let prev=first+20
      for(const [i,r] of group.entries()){
        db.writeUInt16LE(length-prev,8+i*2)
        prev=length
        emit(r.b)
      }
      db.writeUInt32LE(length-first,4)
      idx.writeUInt32LE(index||fault==='valid'?length:fault==='boundary'?first:length+9999,20+j*4)
      if(!index&&!j&&fault==='row')db.writeUInt32LE(length-first-1,4)
      if(!index&&!j&&fault==='cell')db.writeUInt16LE(0,10)
      if(!index&&!j&&fault==='count')db.writeUInt16LE(0x87,0)
      emit(db)
    }
    for(const r of sheet.slice(sheet.indexOf(cells.at(-1))+1))emit(r.b)
  }
  stream.content=Buffer.concat(chunks)
  stream.size=stream.content.length
  return new Blob([XLSX.CFB.write(cfb,{type:'buffer',fileType:'cfb'})])
}

const edits=[{sheet:'First',addr:'A1',raw:450},{sheet:'First',addr:'A33',raw:'새 항목'},{sheet:'Second',addr:'A2',raw:35}]
for(const scenario of ['stale','boundary','valid']){
  test('BIFF8 INDEX and relative row positions after editing two sheets · '+scenario,async()=>{
    const out=await worker.writeLegacy(fixture(scenario),edits)
    const buffer=Buffer.from(await out.arrayBuffer())
    const wb=XLSX.read(buffer,{type:'buffer'})
    assert.equal(wb.Sheets.First.A1.v,450)
    assert.equal(wb.Sheets.First.A33.v,'새 항목')
    assert.equal(wb.Sheets.First.A32.v,31)
    assert.equal(wb.Sheets.Second.A1.v,15)
    assert.equal(wb.Sheets.Second.A2.v,35)
    // SheetJS reads sequentially and can accept corrupt pointers. Check the
    // physical offsets independently instead of relying on a reopen alone.
    const {all}=extract(buffer)
    const ptr=new Map(all.map(r=>[r.p,r]))
    const indices=all.filter(r=>r.t===0x20b)
    const blocks=all.filter(r=>r.t===0xd7)
    assert.equal(indices.length,2)
    assert.equal(blocks.length,3)
    assert.equal(indices[0].b.readUInt32LE(16),0)
    assert.equal(ptr.get(indices[1].b.readUInt32LE(16)).t,0x55)
    assert.deepEqual(indices.flatMap(({b})=>Array.from({length:(b.length-20)/4},(_,i)=>b.readUInt32LE(20+i*4))),blocks.map(r=>r.p))
    for(const {p,b} of blocks){
      let row=p-b.readUInt32LE(4),cell=row+20
      for(let i=8;i<b.length;i+=2){
        cell+=b.readUInt16LE(i)
        assert.equal(ptr.get(row).t,0x208)
        assert.ok([0x203,0xfd].includes(ptr.get(cell).t))
        assert.equal(ptr.get(row).b.readUInt16LE(4),ptr.get(cell).b.readUInt16LE(4))
        row+=20
      }
    }
  })
}
test('refuse to reconstruct a damaged block, row or cell chain',async()=>{
  for(const reason of ['count','row','cell'])await assert.rejects(worker.writeLegacy(fixture(reason),edits),/unsupported/)
})
test('still refuse absent coordinates and sheet copies',async()=>{
  await assert.rejects(worker.writeLegacy(fixture(),[{sheet:'First',addr:'D99',raw:1}]),/position/)
  await assert.rejects(worker.writeLegacy(fixture(),edits,'Copy'),/copy/)
})
