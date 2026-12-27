'use strict'
const fs=require('node:fs'),test=require('node:test'),vm=require('node:vm'),assert=require('node:assert/strict')
const code=fs.readFileSync(require.resolve('../public/day-relations.js'),'utf8')
const day='2026-12-29',ym=day.slice(0,7)
function fixture(){
  const rows=new Map(),db=new Map(),seen=[],closed=[]
  function add(id,g,k,extra={}){
    const row={id,name:id,path:'work/'+id,ym,rootName:'root',g,k,checked:true,handle:{},file:{id},hash:'hash'+id,...extra}
    rows.set(id,row)
    return row
  }
  const store={get:async key=>structuredClone(db.get(key)),commit:async(puts,drop=[])=>{
    for(const [key,v] of puts)db.set(key,structuredClone(v))
    for(const key of drop)db.delete(key)
  },prefix:async pre=>[...db].filter(([k])=>k.startsWith(pre)).map(([,v])=>structuredClone(v))}
  const x={SheetStore:store,SheetPlan:{kinds:{}},ExcelFolder:{state:()=>({})},ExcelLinks:{
    rows,read:async id=>rows.get(id),workerPool:()=>({
      close:()=>closed.push(true),run:async t=>{
        seen.push(t)
        const issues=t.checks.filter(c=>c.raw!==t.file[c.addr]).map(c=>'mismatch '+c.addr)
        return {issues,notes:[],active:t.checks.length||t.peer||t.file.active,evidence:t.file.active,external:t.file.active&&t.audit.bank,accountRows:t.file.accountRows}
      }
    })
  }}
  const api=vm.runInNewContext(code+'\nDayRelations',x)
  const audit=(books=[],d=day,cancel=()=>false)=>api.audit(d,books,()=>{},cancel)
  const write=(traces,pending=false,results=[])=>api.record(day,'src',{pending,jobs:[],results},new Map(traces))
  const one=(a,n)=>({sheet:'sheet',addr:a,raw:n})
  return {audit,write,one,seen,db,rows,closed,api,add}
}
test('multi-hop edits stay scoped to the original workday, including after later saves and restoration',async()=>{
  const {audit,write,one,api,add,rows,seen,closed}=fixture()
  const s=add('src',1,'payroll'),a=add('a',1,'tax'),b=add('b',1,'transfer')
  s.file.A1=50;a.file.B1=10;b.file.C1=40
  await write([['src',{checks:[one('A1',50)]}],['a',{from:'src',checks:[one('B1',10)]}],['b',{from:'a',checks:[one('C1',40)]}]])
  const before=await api.snapshot(day,'src')
  a.file.B1=20;a.file.B2=7
  await write([['a',{from:'src',checks:[one('B1',20),one('B2',7)]}]])
  a.lastDay='2027-01-01'
  assert.equal((await audit()).length,3)
  assert.equal(seen.find(t=>t.file.id==='a').checks.length,2)
  assert.equal((await audit([],'2027-01-02')).length,0)
  a.file.B1=10
  assert.match((await audit()).find(r=>r.src.id==='a').issues[0],/B1/)
  await api.undo(day,'src',false,before)
  assert.ok((await audit()).every(t=>!t.issues.length))
  rows.delete('b')
  assert.ok((await audit()).some(t=>t.issues.some(i=>/찾지/.test(i))))
  await api.undo(day,'src',true)
  assert.ok((await audit()).some(t=>t.issues.some(i=>/반영/.test(i))))
  await api.undo(day,'src',false)
  assert.equal((await audit()).length,0)
  assert.ok(closed.length)
})
test('isolates businesses, low-confidence sources, ambiguous monthly pairs, missing references and pending work',async()=>{
  const {audit,write,add,seen}=fixture()
  const root=add('src',3,'ledger',{refs:['missing']})
  const base=[{src:root,k:'ledger',g:3,issues:[],notes:[]}]
  const docs={relations:{audit:{bank:true}}}
  add('bank',3,'other',docs).file.active=true
  add('archive',3,'tax',docs)
  add('other-folder',3,'bank',{...docs,rootName:'old'})
  add('mall',1,'bank',docs)
  add('summary',1,'feeTotal');add('items',1,'feeDetail')
  add('nov',1,'feeDetail',{ym:'2026-11'})
  await write([],true,[{id:'bank',issues:['not verified']}])
  const books=await audit(base)
  assert.ok(base[0].issues.some(t=>/반영/.test(t)))
  assert.ok(base[0].issues.some(t=>/참고 자료/.test(t)))
  assert.ok(base[0].external)
  assert.equal(base[0].unused.length,1)
  assert.equal(seen.find(t=>t.file.id==='bank').ledger.id,'src')
  assert.ok(!seen.find(t=>t.file.id==='mall').ledger)
  assert.ok(!seen.find(t=>['other-folder','nov'].includes(t.file.id)))
  assert.ok(books.some(b=>b.peer?.id==='items'))
  assert.ok(books.some(b=>b.issues.includes('not verified')))
  add('duplicate',1,'feeDetail')
  assert.ok((await audit(base)).some(t=>t.issues.some(i=>/여러/.test(i))))
})
test('an unrelated account, duplicate statements or a second account with no statement cannot count as covered',async()=>{
  const {audit,add}=fixture()
  const src=add('src',1,'ledger')
  const base=[{src,k:'ledger',g:1,issues:[],notes:[],value:{accounts:[{row:8,income:40},{row:9,moveIn:7},{row:10}]}}]
  const a=add('bank',1,'other',{relations:{audit:{bank:true}}})
  Object.assign(a.file,{active:true,accountRows:[8]})
  await audit(base)
  assert.equal(base[0].external,false)
  assert.match(base[0].notes.join(' '),/계좌 9행/)
  add('another',1,'bank',{file:{id:'another',active:true,accountRows:[9]},relations:a.relations})
  await audit(base)
  assert.equal(base[0].external,true)
  add('copy',1,'bank',{file:{id:'copy',active:true,accountRows:[9]},relations:a.relations})
  assert.ok((await audit(base)).some(t=>t.issues.some(i=>/중복/.test(i))))
})
test('cancelled scan stops before workbook reads and releases the worker',async()=>{
  const {audit,seen,add,closed}=fixture()
  add('vouchers',3,'other',{relations:{audit:{sales:true}}})
  await audit([],day,()=>true)
  assert.equal(seen.length,0)
  assert.equal(closed.length,1)
})
