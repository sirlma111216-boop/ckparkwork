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
