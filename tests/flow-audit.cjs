'use strict'
const test=require('node:test')
const assert=require('node:assert/strict')
global.self=global
require('../public/flow-audit.js')
const {inspect}=FlowAudit
const serial=d=>Date.parse(d)/86400000+25569
const formula=(f,v)=>({t:'n',f,v})
const sheet=values=>Object.fromEntries(Object.entries(values).map(([key,v])=>[key,typeof v==='object'?v:{t:typeof v==='number'?'n':'s',v}]))
const book=(sheets,hidden=[])=>({SheetNames:Object.keys(sheets),Sheets:sheets,Workbook:{Sheets:Object.keys(sheets).map(n=>({Hidden:+hidden.includes(n)}))}})
const ledger=(day,opening=1000)=>sheet({
  D3:serial(day),E4:'수 입',F4:'지 출',A5:'현금',D5:opening,A15:'예금계',D15:0,
  A16:'가용현금',D16:opening,E16:350,F16:190,G16:opening+160,
  A18:'1. 수입내역',B20:'병원비 계좌수입',G20:200,G21:50,A23:'예금수입 계',G23:formula('SUM(G20:G22)',250),
  G24:100,A26:'예금대체',G26:formula('SUM(G24:G25)',100),
  A28:'3. 지출내역',B30:'소모품',D30:'SENSITIVE_PERSON',G30:90,
  A33:'예금지출 계',G33:formula('SUM(G30:G32)',90),G34:100,A35:'예금대체',G35:formula('SUM(G34:G34)',100)
})
test('hospital figures exclude internal transfers and reconcile with account balances',()=>{
  const s=ledger('2026-12-29')
  const rows=inspect(book({'12.29':s,'12.28':ledger('2026-12-28')},['12.28']),'ledger',2)
  assert.deepEqual(rows,[{date:'2026-12-29',income:250,expense:90,opening:1000,closing:1160,issues:[]}])
  s.G30.v=95
  const [again]=inspect(book({'12.29':s}),'ledger',2)
  assert.equal(again.expense,95)
  assert.match(again.issues.join(' '),/지출 합계 불일치/)
  assert.match(again.issues.join(' '),/마감 잔액 불일치/)
  assert.doesNotMatch(JSON.stringify(again),/SENSITIVE_PERSON/)
})
test('sort daily records, skip ambiguous dates and flag carry mismatch',()=>{
  const sheets={'12.30':ledger('2026-12-30'),'12.29':ledger('2026-12-29'),'12.31':ledger('2026-12-29'),unrelated:sheet({D3:serial('2026-12-10')})}
  const rows=inspect(book(sheets),'ledger',2)
  assert.deepEqual(rows.map(x=>x.date),['2026-12-29','2026-12-30'])
  assert.match(rows[1].issues.join(' '),/이월 잔액 불일치/)
  const duplicates=inspect(book({'12.29':sheets['12.29'],'복제':sheets['12.29']}),'ledger',2)
  assert.equal(duplicates.length,1)
  assert.equal(duplicates[0].income,null)
  assert.match(duplicates[0].issues[0],/중복/)
  assert.deepEqual(inspect(book(sheets),'report',2),[])
  assert.deepEqual(inspect(book(sheets),'ledger',0),[])
})
test('daily report uses actual receipt and expense blocks only',()=>{
  const s=sheet({
    B2:'총무과 일일 보고서',E5:'2026년 12월 29일',B102:'수입',D102:200,D103:50,C118:'총계',D118:formula('SUM(D102:D117)',250),
    B119:'지출',C119:'소모품',D119:90,C120:'계좌대체',D120:120,C152:'총계',D152:formula('SUM(D119:D151)',210),
    E160:450,E171:formula('SUM(E160:E170)',450)
  })
  const [r]=inspect(book({'12.29':s}),'report',2)
  assert.deepEqual(r,{date:'2026-12-29',income:250,expense:90,opening:null,closing:null,issues:[]})
  s.E5.v='2026-02-29'
  assert.deepEqual(inspect(book({'02.29':s}),'report',2),[])
})
const branch=()=>sheet({
  K6:'수입',O6:'지출',A16:'가용 자금',G16:1000,K16:500,O16:170,S16:1330,
  A18:'수입내역',C19:'날짜',S19:'금액',C20:'2026.12.29',S20:300,C21:'2026.12.29',S21:100,K21:'은행간 대체',
  C22:'2026.11.30',S22:100,S36:formula('SUM(S20:V35)',500),
  A38:'지출내역',C39:'날짜',S39:'금액',C40:serial('2026-12-29'),S40:70,C41:'2026.12.29',S41:100,K41:'은행간 대체',S80:formula('SUM(S40:V79)',170)
})
test('annual ledgers exclude transfers and stale prior-month rows, checking the original totals separately',()=>{
  for(const g of [1,3]){
    const s=branch()
    const [r]=inspect(book({'2026.12':s}),'ledger',g)
    assert.equal(r.date,'2026-12')
    assert.equal(r.income,300)
    assert.equal(r.expense,70)
    assert.deepEqual(r.days,[{date:'2026-12-29',income:300,expense:70}])
    assert.equal(r.issues.length,1)
    assert.match(r.issues[0],/다른 달 거래 1건/)
    const [stale]=inspect(book({'2027.01':s}),'ledger',g)
    assert.equal(stale.income,null)
    assert.equal(stale.expense,null)
    assert.deepEqual(stale.days,[])
  }
})
test('two-row daily amounts and multiple expense rows roll up by date without counting transfers or old periods',()=>{
  const i=sheet({A1:'수입내역',A2:'(2026.12)',A5:'입금일',A8:serial('2026-12-29'),K8:50,K9:100,Q8:formula('K8+K9',110),
    A10:serial('2026-12-30'),K10:20,Q10:formula('K10+K11',20),Q78:formula('SUM(Q8:Q77)',170)})
  const e=sheet({A1:'지출내역',A2:'(2026.12)',B4:'지출일',C4:'거래처',E4:'금액',B5:serial('2026-12-29'),E5:40,B6:serial('2026-12-29'),E6:10,
    B7:serial('2026-11-30'),E7:20,E153:formula('SUM(E5:E152)',70)})
  const wb=book({'수입(2026.12':i,'지출(2026.12)':e})
  const [r]=inspect(wb,'monthly',2)
  assert.equal(r.income,170)
  assert.equal(r.expense,50)
  assert.deepEqual(r.days,[{date:'2026-12-29',income:150,expense:50},{date:'2026-12-30',income:20,expense:0}])
  assert.match(r.issues.join(' '),/수입 일계 불일치/)
  assert.match(r.issues.join(' '),/다른 달 거래/)
  e.A2.v='2026.11'
  const [bad]=inspect(wb,'monthly',2)
  assert.equal(bad.expense,null)
  assert.match(bad.issues.join(' '),/지출 시트 누락/)
})
