// Hospital ledger fixtures only. No files are written by these tests.
'use strict'
const test=require('node:test')
const assert=require('node:assert/strict')
const fs=require('node:fs'),path=require('node:path'),vm=require('node:vm')
const ctx=vm.createContext({self:{}})
vm.runInContext(fs.readFileSync(path.join(__dirname,'../public/flow-source.js'),'utf8'),ctx)
const day='2032-02-29',sheet='02.29'
const formula=(f,v=0)=>({t:'n',v,f})
function book(changes={}){
  const s={'!ref':'A1:J43'}
  for(const [addr,v] of Object.entries({
    D3:Date.parse(day)/86400000+25569,E4:'수 입',F4:'지 출',
    A5:'현금',A6:'기업(수입)',A7:'기업(지출)',A8:'하나(카드수입)',A9:'하나(공단수입)',
    A15:'예금계',E15:formula('SUM(E6:E14)',1),F15:formula('SUM(F6:F14)',2),
    A18:'수 입 내 역',G19:'금액',A20:'하나',B20:'외래정산',B21:'중간정산',B22:'퇴원정산',B23:'간병비',
    A24:'기업',B24:'병원비 현금수입',B25:'간병비현금수입',A26:'국민',B26:'카드수입',B27:'건강보험',
    G28:formula('SUM($G$20:$G$27)'),G31:formula('SUM(G29:G30)'),A31:'예금대체',
    A33:'지 출 내 역',A35:'기업',G38:formula('SUM(G35:G37)'),A38:'예금지출',
    A42:'예금대체',G42:formula('SUM(G39:G41)'),...changes
  })){
    if(v!=null)s[addr]=typeof v==='object'?v:{t:typeof v==='number'?'n':'s',v}
  }
  return {SheetNames:[sheet],Sheets:{[sheet]:s}}
}
const read=(cells,extra)=>structuredClone(ctx.self.FlowSource.read({wb:book(cells),day,sheet,...extra}))
test('detail rows are primary, account transfers and beneficiary bank details are excluded',()=>{
  const r=read({E6:250,E8:77,F7:90,G20:100,G21:30,G22:-10,G23:40,G24:20,G26:77,G27:70,
    G29:89,G39:89,B35:'물품비',D35:'가상상점',E35:'장갑',G35:'1원',H35:'입금 계좌',J35:'증빙'})
  assert.ok(r.valid)
  assert.deepEqual(r.income,{bank:120,cash:20,card:77,care:40,other:70})
  assert.equal(r.receipts.length,7)
  assert.equal(r.receipts[1].account,'하나')
  assert.deepEqual(r.expenses,[{id:'G35',category:'물품비',payee:'가상상점',memo:'장갑',amount:1,account:'기업',note:'증빙'}])
  assert.ok(!JSON.stringify(r).includes('입금 계좌'))
  assert.ok(r.reportHoldTypes.includes('bank'))
  assert.ok(!r.holdTypes.includes('bank'))
})
test('cash received earlier is excluded only from the report, including prior months and invalid dates',()=>{
  const r=read({B20:'병원비계좌수입',G20:100,B23:'02/25 간병비현금수입',G23:40,
    B24:'02/29 병원비현금수입',G24:20,B25:'1/31 간병비현금수입',G25:15})
  assert.equal(r.income.care,55)
  assert.equal(r.reportIncome.cash,20)
  assert.deepEqual(r.reportDays,['2032-02-25'])
  assert.equal(r.receipts[1].reportDay,'2032-02-25')
  assert.equal(r.reportIncome.bank,100)
  assert.equal(r.reportIncome.care,null)
  assert.ok(r.reportHoldTypes.includes('care'))
  const bad=read({B24:'02/30 병원비 현금수입',G24:18})
  assert.ok(bad.reportHoldTypes.includes('cash'))
  assert.equal(bad.reportIncome.cash,null)
})
test('same-day explicit bank and cash items, including reimbursement and zero, are retained',()=>{
  const r=read({B20:'병원비 계좌수입',G20:90,G23:22,G24:30,G25:12,G26:0})
  assert.deepEqual(r.income,{bank:90,cash:30,card:0,care:34,other:null})
  assert.equal(r.reportIncome.cash,42)
  assert.equal(r.reportIncome.bank,90)
  assert.ok(!r.reportHoldTypes.includes('bank'))
  assert.equal(r.reportIncome.card,0)
})
test('only explicit, unambiguous account types stand in for missing details',()=>{
  const r=read({E5:99,E6:22,E8:120,E9:111,F7:18})
  assert.equal(r.income.card,120)
  assert.equal(r.income.other,111)
  assert.equal(r.income.cash,null)
  assert.ok(r.holdTypes.includes('cash')&&r.holdTypes.includes('bank')&&r.holdTypes.includes('care'))
  assert.ok(r.holdExpenses)
  const t=read({G29:40,E8:160})
  assert.ok(t.holdIncome)
  assert.equal(t.income.card,null)
})
test('empty detail blocks preserve prior values except after an explicit deletion',()=>{
  assert.equal(read({}).holdExpenses,true)
  assert.equal(read({}).holdIncome,true)
  const r=read({},{edited:['G20','G35']})
  assert.deepEqual(r.holdTypes,[])
  assert.equal(r.holdExpenses,false)
  assert.equal(r.income.bank,null)
  assert.deepEqual(r.expenses,[])
})
test('suspect amounts, missing categories and broken formulas cannot delete previous assignments',()=>{
  const r=read({G20:'확인 중',G26:17,G35:{t:'e',v:7}})
  assert.deepEqual(r.holdTypes,['bank'])
  assert.equal(r.income.card,17)
  assert.ok(r.holdExpenses)
  assert.ok(read({B20:'',G20:10}).holdIncome)
  assert.ok(read({G20:formula('G90+G91',100)}).holdTypes.includes('bank'))
  assert.equal(read({G20:formula('80+20',100)}).income.bank,100)
})
test('wrong date, malformed ranges and duplicate dates stop both downstream jobs',()=>{
  const wb=book({})
  wb.Sheets.copy=wb.Sheets[sheet]
  wb.SheetNames.push('copy')
  for(const r of [read({D3:'2032-02-28'}),read({A33:''}),read({G38:formula('SUM(G14:G37)')}),read({},{wb}),read({},{sheet:'absent'})]){
    assert.equal(r.valid,false)
    assert.ok(r.holdExpenses&&r.holdIncome)
  }
  assert.equal(read({D3:'2032년 02월 29일'}).valid,true)
})
test('a transfer subtotal accidentally including the preceding subtotal is isolated and flagged',()=>{
  const r=read({G38:null,A38:null,A40:'예금지출',G40:formula('SUM(G35:G37)'),
    G42:formula('SUM(G39:G41)'),G35:11,B35:'경비',G41:22,F7:33})
  assert.ok(r.valid)
  assert.equal(r.expenses.length,1)
  assert.equal(r.expenses[0].amount,11)
  assert.match(r.issues.join(' '),/대체 합계/)
})
test('older ledgers begin at row 18 and omit two bank accounts',()=>{
  const r=read({A13:'예금계',E13:formula('SUM(E6:E12)',90),F13:formula('SUM(F6:F12)'),
    G17:'금액',A18:'기업',B18:'카드수입',G18:90,G19:null,E8:90,G28:formula('SUM(G18:G27)')})
  assert.ok(r.valid)
  assert.equal(r.income.card,90)
  assert.equal(r.receipts[0].id,'G18')
  assert.equal(r.issues.length,0)
})
