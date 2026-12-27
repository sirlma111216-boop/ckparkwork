'use strict'
const test=require('node:test')
const assert=require('node:assert/strict')
global.self=global
require('../public/day-sales.js')
require('../public/day-approval.js')
const day='2026-12-29',serial=Date.parse(day)/86400000+25569
const fields=values=>Object.fromEntries(Object.entries(values).map(([a,v])=>[a,typeof v==='object'?v:{t:typeof v==='number'?'n':'s',v}]))
const book=(name,s)=>({SheetNames:[name],Sheets:{[name]:s}})
const fx=(f,v)=>({t:'n',v,f})
function form(r,when,overrides={}){
  return fields({
    ['K'+(r-2)]:'지 출 품 의 서',['A'+r]:'작성 일자',['F'+r]:when,
    ['A'+(r+9)]:'제 목',['F'+(r+9)]:'가상 전기요금 납부의 건',
    ['M'+(r+18)]:100,['M'+(r+19)]:fx('60-10',50),
    ['E'+(r+20)]:'합계',['M'+(r+20)]:fx('SUM(M'+(r+18)+':U'+(r+19)+')',150),
    ['F'+(r+22)]:'2) 총지급 금액 :',['L'+(r+22)]:fx('M'+(r+20),150),...overrides
  })
}
const ledger=(more={})=>book('2026.12',fields({
  A2:'상가',K6:'수입',O6:'지출',A12:'2. 수입내역',C13:'날짜',S13:'금 액',
  C14:serial,K14:'가상전기요금',S14:150,S20:fx('SUM(S14:V19)',150),
  A22:'3. 지출내역',C23:'날짜',S23:'금액',C24:day,K24:'가상전기요금',S24:150,S27:fx('SUM(S24:V26)',150),...more
}))
const check=(s,t=ledger(),g=1)=>DayApproval.check(book('지출',s),t,day,g)
test('find repeated approval forms far down the worksheet and compare exact payment subject, date and amount',()=>{
  const s={...form(4,'2026.12.04'),...form(944,'2026. 12. 29'),...form(2604,'2026.12.31')}
  const before=JSON.stringify(s)
  assert.equal(DayApproval.scan(book('지출',s)),true)
  const result=check(s)
  assert.equal(result.active,true)
  assert.equal(result.count,1)
  assert.equal(result.matched,1)
  assert.deepEqual(result.issues,[])
  assert.match(result.notes.join(' '),/작성일.*출금일/)
  assert.doesNotMatch(JSON.stringify(result),/가상|150/)
  assert.equal(JSON.stringify(s),before)
  assert.equal(check(form(4,serial,{K2:'지출결의서'}),ledger({A2:'아키디컬'}),3).matched,1)
})
test('a payment, a tenant assessment and filing labels are distinct records',()=>{
  const binder=book('지출',fields({A1:'관리번호',A9:'작성년도',A17:'보존기간',A25:'분류번호'}))
  assert.equal(DayApproval.scan(binder),false)
  assert.equal(DayApproval.check(binder,ledger(),day,3),null)
  assert.equal(check(form(4,'2026.12.17')).active,false)
  assert.equal(check(form(4,day,{K2:'상가품의서',F26:'2) 총부과금액'})).matched,0)
  assert.equal(check(form(4,day),null).matched,0)
  const hidden=book('지출',form(4,day))
  hidden.Workbook={Sheets:[{Hidden:1}]}
  assert.equal(DayApproval.scan(hidden),false)
})
test('no false matches from equal amounts, duplicates, bank transfers, another site or another date',()=>{
  const s=form(4,day)
  for(const diff of [{K24:'다른 지급처'},{C24:serial-1},{G24:'계좌대체'},{A2:'아키디컬'},{S24:140},
    {K25:'가상전기요금',C25:serial,S25:150}]){
    const result=check(s,ledger(diff))
    assert.equal(result.matched,0)
    assert.ok(result.issues.length)
  }
  assert.equal(check({...s,...form(40,day)}).matched,0)
})
test('verify nested subtotal, detect stale or external formulas and support an amount printed inline',()=>{
  const text=form(4,day,{F26:'3) 납부금액 : 150원'})
  delete text.L26
  assert.equal(check(text).matched,1)
  for(const diff of [{F26:'3) 납부금액 : 151원'},{M22:99},{M23:fx('60-10',70)},{M24:fx("'다른 시트'!M24",150)},
    {M24:fx('SUM(M1:M23)',150)},{M24:fx('M24',150)}]){
    const result=check({...text,...fields(diff)})
    assert.equal(result.matched,0)
    assert.ok(result.issues.length)
  }
})
