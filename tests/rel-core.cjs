'use strict'
const test=require('node:test')
const assert=require('node:assert/strict')
global.self=global
const X=global.XLSX=require('../public/vendor/xlsx.full.min.js')
for(const name of ['sheet-calc','rel-index','rel-tables','rel-core','rel-formulas'])require('../public/'+name+'.js')
const day='2026-12-29',ym=day.slice(0,7),sheet='정산'
const head=['전표번호','거래일자','거래처명','금 액 (원)','메모']
const row=['EX-1',day,'예시상점',15000,'가상 자료']
const cell=(addr,raw,before)=>({sheet,addr,raw,before})
const doc=(id,rows=[head,row],k='expense')=>{
  const wb=X.utils.book_new()
  X.utils.book_append_sheet(wb,X.utils.aoa_to_sheet(rows),sheet)
  return {id,k,wb,ym,g:2,name:id+'.xlsx',rootName:'테스트',relations:{keys:RelTables.scan(wb)}}
}
const source=()=>doc('카드',[head,[...row.slice(0,3),19300,'수정']],'card')
const context=()=>({day,ym,source:source(),changes:[cell('D2',19300,15000),cell('E2','수정','가상 자료')]})
test('Preserve other held changes and the original expected value through repeated source saves',()=>{
  const pending=[cell('D2',22,15),cell('D3',5,4)]
  assert.deepEqual(RelCore.merge(pending,[cell('D2',33,22)]),[cell('D2',33,15),pending[1]])
  const src=source(),t=doc('이전')
  assert.deepEqual(RelCore.delta(src,t.wb,[{sheet,addr:'D2',derived:true}]),[{...cell('D2',19300,15000),derived:true}])
})
test('Only actual edits and reversions participate in a local change set',()=>{
  const s=source(),t=doc('이전')
  s.wb.Sheets[sheet].F2={t:'n',f:'D2+1',v:19301}
  const fields=['D2','D2','F2','A2'].map(addr=>({sheet,addr}))
  assert.deepEqual(RelCore.delta(s,t.wb,fields),[cell('D2',19300,15000)])
  assert.deepEqual(RelCore.delta(t,s.wb,[fields[0]]),[cell('D2',15000,19300)])
  delete s.wb.Sheets[sheet].D2
  assert.deepEqual(RelCore.delta(s,t.wb,fields),[cell('D2','',15000)])
  s.wb.Sheets[sheet]['!protect']={}
  assert.deepEqual(RelCore.delta(s,t.wb,fields),[])
})
test('Composite records are keyed by all three columns and use named fields across different column orders',()=>{
  const ctx=context()
  const target=doc('결의',[
    ['거래일자','금액','거래처명','메모','전표번호'],
    [day,15000,'예시상점','보존','EX-2'],
    [day,15000,'예시상점','보존','EX-1']
  ])
  assert.deepEqual(RelTables.plan({...ctx,target}).edits,[{sheet,addr:'B3',raw:19300,expected:15000,reason:'금액'}])
  assert.deepEqual(RelTables.plan({...ctx,target,changes:[...ctx.changes,cell('A2','EX-1','EX-2')]}).edits,[])
  for(const i of [0,1,2]){
    const modified=row.slice()
    modified[i]='불일치'
    assert.deepEqual(RelTables.plan({...ctx,target:doc('결의',[head,modified])}).edits,[])
  }
  const repeat=doc('결의',[head,row,row])
  const duplicate=RelTables.plan({...ctx,target:repeat})
  assert.deepEqual(duplicate.edits,[])
  assert.equal(duplicate.issues.length,1)
  assert.deepEqual(RelTables.plan({...ctx,source:repeat,target}).edits,[])
  target.wb.Sheets[sheet].B3.f='1+1'
  assert.deepEqual(RelTables.plan({...ctx,target}).edits,[])
})
test('Select skips missing, different business, folder and unrelated periods and avoids redoing the daily flow',()=>{
  const ctx=context(),a=doc('결의'),b={...doc('외부'),ym:'2027-01',relations:{links:[ctx.source.name]}}
  const skip=[{missing:true},{rootName:'다른 폴더'},{g:1},{ym:'2026-11'},{k:'card'}].map((props,i)=>({...doc(String(i)),...props}))
  const docs=[ctx.source,a,b,...skip]
  const selected=RelCore.select(ctx,docs,[])
  assert.deepEqual(selected.map(r=>r.id),[a.id,b.id])
  assert.ok(selected[0].table)
  assert.ok(selected[1].external)
  assert.equal(RelCore.plan(ctx,a,selected[0],[]).edits[0].raw,19300)
  assert.deepEqual(RelCore.select({...ctx,changes:[]},docs,[]),[])
  const ambiguous=RelCore.select(ctx,[...docs,{...ctx.source,id:'복제',g:1}],[])[1]
  assert.ok(ambiguous.ambiguous)
  assert.ok(!ambiguous.external)
  ctx.source.k='ledger'
  const mod={routes:{ledger:['monthly','report']}}
  const ledgerDocs=[ctx.source,doc('월간',undefined,'monthly'),doc('일간',undefined,'report')]
  assert.equal(RelCore.select(ctx,ledgerDocs,[mod]).length,2)
  assert.equal(RelCore.select({...ctx,standardFlow:true},ledgerDocs,[mod]).length,0)
})
test('Cell history preserves another writer’s manual correction and rejects mixed or inconsistent edits',()=>{
  const ctx=context(),t=doc('결의'),s=ctx.source.id
  const plan=RelTables.plan({...ctx,target:t})
  const first=RelCore.protect(t,plan,s)
  assert.equal(first.edits.length,1)
  t.wb.Sheets[sheet].D2.v=19300
  const second={issues:[],edits:[cell('D2',20100)]}
  assert.equal(RelCore.protect(t,second,s,first.records).edits[0].raw,20100)
  assert.equal(RelCore.protect(t,second,'타 문서',first.records).conflict,true)
  assert.equal(RelCore.protect(t,plan,s,first.records).matched,1)
  t.wb.Sheets[sheet].D2.v=19900
  second.edits.unshift(cell('F2',50))
  const held=RelCore.protect(t,second,s,first.records)
  assert.equal(held.conflict,true)
  assert.deepEqual(held.edits,[])
  assert.deepEqual(held.records,{})
  const collision={issues:[],edits:[cell('F2',50),cell('F2',70)]}
  assert.equal(RelCore.protect(t,collision,s).conflict,true)
})
test('Protected sheets, hidden cells, merges, legacy blanks, formulas and invalid addresses remain unchanged',()=>{
  for(const inject of [
    (w,t)=>{t.wb.Workbook={Sheets:[{Hidden:1}]}},
    w=>{w['!protect']={}},
    w=>{w['!rows']=[{},{hidden:true}]},
    w=>{w['!cols']=[{},{},{},{hidden:true}]},
    w=>{w['!merges']=[X.utils.decode_range('C2:D2')]},
    w=>{w.D2.f='10000+5000'},
    w=>{w.D2.F='D2:D4'},
    (w,t)=>{t.legacy=true;delete w.D2}
  ]){
    const ctx=context(),t=doc('결의'),plan=RelTables.plan({...ctx,target:t})
    inject(t.wb.Sheets[sheet],t)
    const result=RelCore.protect(t,plan,'원본')
    assert.ok(result.conflict)
    assert.deepEqual(result.edits,[])
  }
  for(const addr of ['A0','XFE1','A1048577','D2:A3','??']){
    assert.equal(RelCore.protect(doc('결의'),{edits:[cell(addr,1)],issues:[]},'원본').conflict,true)
  }
})
test('Multiple matching records for the same purpose require a remembered, still-present choice',()=>{
  const plans=['A','B','C'].map((id,i)=>({id,k:'expense',scope:i===2?'별도':'같음',hit:true,issues:[]}))
  const first=RelCore.choose(plans)
  assert.deepEqual(first.selected.map(p=>p.id),['C'])
  assert.deepEqual(first.holds[0].candidates,['A','B'])
  const pref={[first.holds[0].slot]:'B'}
  assert.deepEqual(RelCore.choose(plans,pref).selected.map(p=>p.id),['B','C'])
  assert.equal(RelCore.choose([plans[0]],pref).selected.length,0)
  assert.equal(RelCore.choose(plans.map(p=>({...p,explicit:true}))).selected.length,3)
})
test('Local external references keep formulas intact and project numeric caches only for the edited workbook',()=>{
  assert.equal(RelIndex.filename('file:///X:/자료/%EC%B9%B4%EB%93%9C.XLSX'),'카드.xlsx')
  const ctx=context(),target=doc('참조')
  ctx.changes=ctx.changes.slice(0,1)
  const ws=target.wb.Sheets[sheet]
  target.relations.links=['별도.xlsx',ctx.source.name]
  for(const [a,f] of Object.entries({F2:"'[2]정산'!$D$2*2",G2:'[2]정산!D2+10',H2:'[1]정산!D2',I2:'[2]정산!C2'})){
    ws[a]={t:'n',f,v:0}
  }
  ws['!ref']='A1:I2'
  const before=JSON.stringify(target.wb)
  const result=RelFormulas.project(ctx,target,[])
  assert.deepEqual(result.caches,[{sheet,values:{F2:38600,G2:19310}}])
  assert.equal(JSON.stringify(target.wb),before)
  assert.deepEqual(RelFormulas.project(ctx,{...target,legacy:true},[]).caches,[])
  target.relations.links=['별도.xlsx']
  assert.deepEqual(RelFormulas.project(ctx,target,[]).caches,[])
})
