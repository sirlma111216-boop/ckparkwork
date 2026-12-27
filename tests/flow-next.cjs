'use strict'
const test=require('node:test'),assert=require('node:assert/strict')
const fs=require('node:fs'),vm=require('node:vm')
const month=(ym,n)=>new Date(Date.UTC(+ym.slice(0,4),+ym.slice(5,7)-1+n,1)).toISOString().slice(0,10)
const ym='2026-12',jan='2027-01'
function fixture(){
  const rows=new Map()
  const book=(g,k,flowMonths)=>{const id=rows.size+1;rows.set(id,{id,g,k,ym,flowMonths,handle:true,dir:true,rootName:'local',name:id+'.xlsx',checked:true});return rows.get(id)}
  const lib=vm.runInNewContext(fs.readFileSync('public/flow-next.js','utf8')+'\nNextBooks',{ExcelLinks:{rows},month})
  return {book,lib}
}
test('a fallback indexing month cannot make an archive the source for a new year',()=>{
  const {lib,book}=fixture()
  const old=book(2,'ledger',['2025-12'])
  old.lastDay=ym+'-31'
  book(2,'ledger',[])
  const current=book(2,'ledger',[ym])
  const job=lib.plan(ym)[0]
  assert.equal(job.src,current)
  assert.equal(job.reason,'')
  assert.ok(job.name.includes('2027.01'))
  book(2,'ledger',[ym])
  assert.match(lib.plan(ym)[0].reason,/중복/)
})
test('existing new year files are kept and duplicate destinations are flagged',()=>{
  const {lib,book}=fixture()
  book(2,'report',[ym]);book(2,'monthly',[ym])
  book(2,'report',[jan])
  assert.match(lib.plan(ym)[1].reason,/기존/)
  assert.equal(lib.plan(ym)[2].reason,'')
  book(2,'report',[jan])
  assert.match(lib.plan(ym)[1].reason,/중복/)
})
test('annual site workbooks only split files at the year boundary',()=>{
  const {lib,book}=fixture()
  book(1,'ledger',['2026-11',ym]);book(3,'ledger',[ym])
  assert.match(lib.plan(ym)[3].name,/상가.*2027/)
  assert.match(lib.plan(ym)[4].name,/아키디컬.*2027/)
  book(1,'ledger',[jan])
  assert.match(lib.plan(jan)[3].reason,/같은 파일/)
  assert.match(lib.plan(ym)[3].reason,/기존/)
  assert.equal(lib.plan(ym)[4].reason,'')
})
test('rollover never writes back into the source if the parent folder changed',async()=>{
  const {lib,book}=fixture()
  const src=book(2,'monthly',[ym])
  src.path='closing/2026년/last.xlsx'
  const dir={calls:[],async getDirectoryHandle(n,opt){this.calls.push([n,opt]);return this},async isSameEntry(){return false}}
  const next=vm.runInNewContext(fs.readFileSync('public/flow-next.js','utf8')+'\nNextBooks',{month,ExcelFolder:{root:async()=>Object.assign(dir,{name:'local'})}})
  await assert.rejects(()=>next.folder(src,jan),/폴더/)
  assert.ok(dir.calls.every(([,options])=>!options))
  assert.equal((await lib.folder(src,ym)).dir,src.dir)
})
