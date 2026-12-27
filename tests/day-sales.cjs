'use strict'
const test=require('node:test')
const assert=require('node:assert/strict')
global.self=global
require('../public/day-sales.js')
const day='2026-12-29',serial=Date.parse(day)/86400000+25569
const sheet=values=>Object.fromEntries(Object.entries(values).map(([key,v])=>[key,typeof v==='object'?v:{t:typeof v==='number'?'n':'s',v}]))
const book=(name,s)=>({SheetNames:[name],Sheets:{[name]:s}})
const sales=(extra={})=>book('Sheet1',sheet({
  A1:'구분',B1:'전표일자',C1:'번호',D1:'거래처',E1:'사업자(주민)번호',F1:'품명',G1:'공급가액',H1:'부가세',I1:'합계',
  A2:'매출',B2:day,D2:'주식회사 가상문구',G2:100,H2:10,I2:110,
  A3:'매입',B3:serial,D3:'가상유통',G3:300,H3:30,I3:330,
  A4:'매출',B4:'합계',D4:'합계',G4:100,H4:10,I4:110,
  A5:'매입',B5:'월계',D5:'월계',G5:300,H5:30,I5:330,...extra
}))
const ledger=(extra={})=>book('2026.12',sheet({
  A2:'상가',K6:'수입',O6:'지출',A12:'2. 수입내역',C13:'날짜',S13:'금 액',
  C14:serial,K14:'㈜가상문구',S14:110,S20:{f:'SUM(S14:V19)',v:110},
  A22:'3. 지출내역',C23:'날짜',S23:'금액',C24:day,W24:'가상유통',S24:330,S27:{f:'SUM(S24:V26)',v:330},...extra
}))
const check=(a={},b={})=>DaySales.check(sales(a),ledger(b),day,1)
test('voucher scan recognizes a current table, ignores grouped totals and exposes no transaction details',()=>{
  const a=sales(),b=ledger(),before=JSON.stringify([a,b])
  assert.equal(DaySales.scan(a),true)
  assert.equal(DaySales.scan(b),false)
  const result=DaySales.check(a,b,day,1)
  assert.equal(result.recognized,true)
  assert.equal(result.active,true)
  assert.equal(result.count,2)
  assert.equal(result.matched,2)
  assert.deepEqual(result.issues,[])
  assert.match(result.notes.join(' '),/전표일.*결제일/)
  assert.doesNotMatch(JSON.stringify(result),/가상|330|110/)
  assert.equal(JSON.stringify([a,b]),before)
})
test('wrong date, direction, vendor, amount, transfers and invalid arithmetic never qualify',()=>{
  for(const diff of [{B2:'2026-12-30'},{A2:'매입'},{D2:'가상문구본점'},{G2:101,I2:111},{H2:9},{D2:''}]){
    assert.equal(check(diff).matched,1)
  }
  assert.match(check({H2:8}).issues.join(' '),/공급가액/)
  assert.equal(check({},{G14:'계좌대체'}).matched,1)
  assert.equal(check({},{C24:serial-1}).matched,1)
  assert.equal(check({},{W24:'가상유통 본사'}).matched,1)
  assert.equal(check({},{A2:'아키디컬'}).matched,0)
})
test('duplicate vouchers and duplicate postings both prevent reusing a matching line',()=>{
  const a=check({A6:'매출',B6:day,D6:'가상문구',G6:100,H6:10,I6:110})
  assert.equal(a.count,3)
  assert.equal(a.matched,1)
  assert.match(a.issues.join(' '),/중복/)
  const b=check({},{C15:serial,K15:'가상문구',S15:110})
  assert.equal(b.matched,1)
  assert.match(b.issues.join(' '),/중복/)
})
test('inactive and unrecognized sheets are distinct from missing or duplicate ledger tabs',()=>{
  const a=sales(),b=ledger()
  assert.equal(DaySales.check(b,b,day,1),null)
  assert.equal(DaySales.check(a,b,day,2),null)
  assert.equal(DaySales.check(a,b,'2026-12-28',1).active,false)
  assert.equal(DaySales.check(a,b,'2026-12-28',1).count,0)
  assert.equal(DaySales.check(a,null,day,1).matched,0)
  b.SheetNames.push('2026-12')
  b.Sheets['2026-12']=b.Sheets['2026.12']
  assert.equal(DaySales.check(a,b,day,1).matched,0)
  a.Workbook={Sheets:[{Hidden:1}]}
  assert.equal(DaySales.scan(a),false)
})
