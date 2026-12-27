'use strict'
const test=require('node:test')
const assert=require('node:assert/strict')
global.self=global
require('../public/flow-sites.js')
require('../public/flow-audit.js')
const cell=v=>({t:typeof v==='number'?'n':'s',v})
const fx=(f,v)=>({t:'n',f,v})
function journal(open=1000,extra={}){
  const entries=[
    ['A7','현금'],['A8','국민은행'],['A9','기업은행'],['A10','총계'],
    ['G6','전일잔액'],['K6','수입'],['O6','지출'],['S6','금일잔액'],
    ['A12','수입내역'],['C13','날짜'],['S13','금액'],
    ['A20','지출내역'],['C21','날짜'],['S21','금액'],
    ['G7',0],['G8',open],['G9',0],['G10',open],['K8',100],['O8',20],
    ['A14','국민'],['C14','2026-02-08'],['S14',100],['A22','국민'],['C22','2026-02-19'],['S22',20]
  ]
  return {...Object.fromEntries(entries.map(([a,v])=>[a,cell(v)])),
    S7:fx('G7+K7-O7',0),S8:fx('G8+K8-O8',open+80),S9:fx('G9+K9-O9',0),
    K10:fx('SUM(K7:N9)',100),O10:fx('SUM(O7:R9)',20),S10:fx('SUM(S7:V9)',open+80),
    S19:fx('SUM(S14:V18)',100),S27:fx('SUM(S22:V26)',20),...extra}
}
function check(current,first=journal()){
  const wb={SheetNames:['2026.02','2026.03'],Sheets:{'2026.02':first,'2026.03':current}}
  const snapshot=JSON.stringify(wb)
  const records=FlowAudit.inspect(wb,'ledger',3)
  if(!records[1].advice&&!records[1].issues.some(v=>v.includes('전월과 동일')))FlowSites.reconcile(wb,3,records)
  assert.equal(JSON.stringify(wb),snapshot)
  return records[1]
}
const sameMonth={C14:cell('2026-03-08'),C22:cell('2026-03-19')}
test('roll forward an incorrect total only when row balances and the prior closing all agree',()=>{
  const tab=journal(1080,{...sameMonth,G10:cell(1000)})
  const after=check(tab)
  assert.equal(after.opening,1080)
  assert.equal(after.closing,1160)
  assert.deepEqual(after.issues,[])
  assert.match(after.advice.join(' '),/G10/)
  assert.equal(check(tab,journal(999)).opening,1000)
  assert.equal(check({...tab,S8:cell(1100)}).opening,1000)
  assert.equal(check({...tab,S14:cell(99)}).opening,1000)
})
test('dated subtotals stay separate from reconciled month totals',()=>{
  const tab=journal(1080,{C14:cell('2026-03-08')})
  const rec=check(tab)
  assert.equal(rec.expense,0)
  assert.deepEqual(rec.bookTotals,{income:100,expense:20})
  assert.match(rec.issues[0],/C22/)
  assert.equal(check({...tab,C22:cell('2025-02-28')}).bookTotals,undefined)
  assert.equal(check({...tab,S8:cell(99)}).bookTotals,undefined)
  assert.equal(check({...tab,S22:cell(19)}).bookTotals,undefined)
})
test('spot copied prior rows without substituting zero or carrying a stale closing value',()=>{
  const rec=check(journal())
  assert.equal(rec.income,null)
  assert.equal(rec.closing,null)
  assert.equal(rec.bookTotals,undefined)
  assert.match(rec.issues[0],/전월과 동일/)
  assert.doesNotMatch(check(journal(1000,{K14:cell('다른 입금')})).issues.join(' '),/전월과 동일/)
})
test('two matching legs of a transfer across dates must still show a date warning',()=>{
  const label=cell('국민은행→기업은행 대체')
  const tab=journal(1080,{...sameMonth,K14:label,K22:label,A14:cell('기업'),S14:cell(20),S19:fx('SUM(S14:V18)',20),
    K8:cell(0),K9:cell(20),K10:cell(20),S8:cell(1060),S9:cell(20),S10:cell(1080)})
  const r=check(tab)
  assert.equal(r.income,0)
  assert.equal(r.expense,0)
  assert.match(r.issues.join(' '),/C14·C22/)
  assert.match(check({...tab,A14:cell('국민')}).issues.join(' '),/금액 불일치/)
})
const book=(s,other={})=>{
  const Sheets={'2026.02':s,...other}
  return {Sheets,SheetNames:Object.keys(Sheets)}
}
const inspect=(s,day='2026-02-08',g=1)=>FlowAudit.inspect(book(s),'ledger',g,day)[0]
test('annual books verify dated balances, actual bank merges, aliases and an inactive day',()=>{
  const tab=journal(1000,{A8:cell('새마을금고'),A14:cell('새마을'),A22:cell('새마을'),
    S14:cell(60),S15:cell(40),C15:cell('2026-02-09'),
    '!merges':[{s:{c:0,r:13},e:{c:1,r:14}}]})
  for(const g of [1,3]){
    const rec=inspect(tab,'2026-02-08',g)
    assert.equal(rec.monthCheck.matched,true)
    assert.equal(rec.monthCheck.sheetIncome,100)
    assert.equal(rec.monthCheck.detailExpense,20)
    assert.equal(rec.monthCheck.incomeDiff,0)
    assert.equal(rec.day.count,1)
    assert.equal(rec.day.opening,1000)
    assert.equal(rec.day.closing,1060)
    assert.equal(rec.day.accounts[1].closing,1060)
    assert.equal(rec.days.at(-1).closing,1080)
    assert.doesNotMatch(JSON.stringify(rec),/새마을|국민|기업/)
    const empty=inspect(tab,'2026-02-15',g).day
    assert.equal(empty.empty,true)
    assert.equal(empty.count,0)
    assert.equal(empty.opening,1100)
    assert.equal(empty.closing,1100)
  }
  delete tab['!merges']
  const broken=inspect(tab,'2026-02-15')
  assert.equal(broken.day.empty,false)
  assert.equal(broken.day.income,null)
  assert.equal(broken.day.closing,null)
  assert.equal(broken.monthCheck.matched,false)
})
test('the annual check separates internal movements, protects totals and flags blank amounts',()=>{
  const label=cell('국민 → 기업 대체')
  const tab=journal(1000,{K14:label,K22:label,A14:cell('기업'),S14:cell(20),S19:fx('SUM(S14:V18)',20),
    K8:cell(0),K9:cell(20),K10:cell(20),S8:cell(980),S9:cell(20),S10:cell(1000),C22:cell('2026-02-08')})
  const {day,monthCheck}=inspect(tab)
  assert.equal(monthCheck.matched,true)
  assert.deepEqual([day.income,day.expense,day.moveIn,day.moveOut],[0,0,20,20])
  assert.deepEqual(day.accounts.map(a=>a.closing),[0,980,20])
  assert.equal(day.empty,false)
  const altered=inspect({...tab,K10:cell(22)})
  assert.equal(altered.monthCheck.incomeDiff,2)
  assert.equal(altered.monthCheck.matched,false)
  assert.equal(altered.day.closing,null)
  const partial=inspect({...tab,C16:cell('2026-02-11')},'2026-02-11')
  assert.equal(partial.day.empty,false)
  assert.match(partial.day.issues.join(' '),/S16/)
})
test('day stamps cover the opening, the account group and current entries, excluding later totals',async()=>{
  const s=journal(),wb=book(s),stamp=()=>FlowAudit.dayStamp(wb,'ledger','2026-02-08',1)
  const before=await stamp()
  assert.match(before,/^[0-9a-f]{64}$/)
  s.S22=cell(100)
  s.O8=cell(100)
  s.S10=cell(1000)
  assert.equal(await stamp(),before)
  s.W14=cell('당일 비고')
  assert.notEqual(await stamp(),before)
  delete s.W14
  s.G8=cell(500)
  assert.notEqual(await stamp(),before)
  s.G8=cell(1000)
  assert.equal(await stamp(),before)
  assert.equal(await FlowAudit.dayStamp(wb,'ledger','2026-01-08',1),undefined)
  assert.notEqual(await FlowAudit.dayStamp(wb,'ledger','2026-02-08',3),before)
  const quiet=await FlowAudit.dayStamp(wb,'ledger','2026-02-15',1)
  assert.ok(quiet)
  s.S14=cell(62)
  assert.notEqual(await FlowAudit.dayStamp(wb,'ledger','2026-02-15',1),quiet)
})
test('untimed forecast sheets are checked internally and never count as cash transactions',()=>{
  const f={A1:cell('지출예상금액'),A4:cell('대출이자'),A5:cell('토지세'),A10:cell('12월까지 필요예상금액'),
    C8:cell(7),C9:cell(9),C10:cell(16)}
  for(const c of 'BCD')for(const r of [4,5,6])f[c+r]=cell(r===6?3:r-3)
  const check=()=>FlowAudit.inspect(book(journal(),{Sheet1:f}),'ledger',3,'2026-02-08')[0]
  assert.deepEqual(check().related,[{kind:'forecast',checked:4,matched:true}])
  f.B6=cell(0)
  assert.equal(check().related[0].matched,false)
  assert.equal(check().monthCheck.matched,true)
  assert.equal(check().day.income,100)
})
