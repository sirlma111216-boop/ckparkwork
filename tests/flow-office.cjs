'use strict'
const test=require('node:test')
const assert=require('node:assert/strict')
global.self=global
const X=global.XLSX=require('../public/vendor/xlsx.full.min.js')
for(const key of ['excel-match','flow-source','flow-office'])require('../public/'+key+'.js')
const {attach,evidence,compare}=FlowOffice
const serial=d=>Date.parse(d)/86400000+25569
const d='2026-12-29',next='2026-12-30'
const formula=(f,v)=>({t:'n',f,v})
const book=(rows,name)=>({SheetNames:[name],Sheets:{[name]:X.utils.aoa_to_sheet(rows)}})
function fixture(k,date,sum,n,name,values={}){
  const ws={'!ref':'A1:J36'}
  for(const [key,v] of Object.entries({...n,...values}))ws[key]=typeof v==='object'?v:{t:typeof v==='number'?'n':'s',v}
  const wb={SheetNames:[name],Sheets:{[name]:ws}}
  const records=attach(wb,k,[{date,income:sum,expense:0}])
  return {g:2,k,records}
}
function ledger(date,bank,care,cash=0,tag='병원비현금수입'){
  return fixture('ledger',date,bank+care+cash+30,{
    D3:serial(date),E4:'수입',F4:'지출',
    B20:'가상입금자 중간정산',G20:bank,B21:'간병비',G21:care,
    B22:tag,G22:cash,B23:'카드수입',G23:30,
    G25:formula('SUM(G20:G24)',bank+care+cash+30),G28:formula('SUM(G26:G27)',0),
    A29:'지출 내역',G33:formula('SUM(G30:G32)',0),G36:formula('SUM(G34:G35)',0)
  },date.slice(5).replace('-','.'))
}
function report(date,bank,cash,extra={},card=30){
  return fixture('report',date,bank+cash+card,{
    E5:serial(date),B10:'수입',C10:'병원비 계좌수입',D10:bank,
    C11:'병원비 현금수입',D11:cash,C12:'카드수입',D12:card,
    D14:formula('SUM(D10:D13)',bank+cash+card)
  },date.slice(5).replace('-','.'),extra)
}
function accounts(rows){
  const heads=['입금일','','입금액','입금자','환자명','구분','병원비','간병비','마감일']
  while(heads.length<16)heads.push('')
  heads.push('입금일','입금자','환자명','구분','외래정산','중간정산','중도금','퇴원정산','병원비총계','간병비','총계')
  const s=book([heads,...rows.map(([dep,closed,med,care,offset=0])=>[
    serial(dep),'',med+care,'가상입금자','가상수납자','계좌',med,care,serial(closed),'','','','','','','',
    serial(dep),'가상입금자','가상수납자','계좌',0,med,0,0,med,care,med+care+offset
  ])],'국민')
  return {g:2,k:'bank',records:evidence(s,'bank')}
}
const speech=[ledger(d,100,40),ledger(next,100,40,50,'12/29 병원비현금수입'),report(d,140,50)]
const bank=accounts([[d,d,80,10],[d,next,20,30]])
test('cash is compared on the explicit collection date, never by matching an arbitrary amount',()=>{
  const result=compare(speech,next)
  assert.match(result.get(d).income,/수납일/)
  assert.equal(result.get(d).expense,undefined)
  assert.equal(compare(speech,d).size,0)
  assert.equal(compare([...speech,speech[1]],next).size,0)
  const moved=ledger(next,100,40,50,'12/28 병원비현금수입')
  assert.equal(compare([speech[0],moved,speech[2]],next).size,0)
  const rows=[['날짜','양방현금','한방현금','진료비합계','간병비현금'],[serial(d),49,0,49,0]]
  assert.equal(compare([...speech,{g:2,k:'cash',records:evidence(book(rows,'현금'),'cash')}],next).size,0)
})
test('closing day requires complete balanced account evidence, a direct matching basis and every other amount unchanged',()=>{
  const a=ledger(d,100,40),b=report(d,90,0)
  assert.match(compare([a,b,bank],d).get(d).income,/마감일/)
  assert.equal(compare([a,b],d).size,0)
  for(const bad of [
    accounts([[d,d,80,10],[d,next,20,30,1]]),
    accounts([[d,d,80,10],[d,next,21,29]]),
    accounts([[d,d,80,10],[d,d,20,30]]),
    {...bank,g:3}
  ])assert.equal(compare([a,b,bad],next).size,0)
  assert.equal(compare([a,b,bank,bank],next).size,0)
  assert.equal(compare([a,report(d,90,0,{},31),bank],next).size,0)
  assert.equal(compare([a,report(d,91,0),bank],next).size,0)
  assert.equal(compare([a,report(d,90,0,{C13:'병원비 계좌수입'}),bank],next).size,0)
  assert.doesNotMatch(JSON.stringify([a,b,bank]),/가상입금자|가상수납자|국민/)
})
test('mixed timing, date tab fallback and explicit medical policy never waive expense differences',()=>{
  const wrongHeader=report(d,90,55,{E5:serial(next)})
  wrongHeader.records[0].expense=130
  const both=compare([speech[0],ledger(next,100,40,55,'12/29 병원비현금수입'),wrongHeader,bank],next)
  assert.match(both.get(d).income,/수납일.*마감일/)
  assert.equal(both.get(d).expense,undefined)
  const l=ledger(d,100,40),r=report(d,100,0)
  assert.equal(compare([l,r],d).size,0)
  l.medical=[d]
  assert.match(compare([l,r],d).get(d).income,/간병비 제외/)
  assert.equal(compare([l,report(d,100,1)],d).size,0)
})
test('settlement from a prior holiday requires a matching ledger total and a non-working day',()=>{
  const prev='2026-12-28'
  const proof=accounts([[prev,d,20,30],[d,d,80,10]])
  const books=[ledger(d,100,40),report(d,90,0),proof]
  assert.equal(compare(books,d,()=>false).size,0)
  assert.match(compare(books,d,day=>day===prev).get(d).income,/마감일/)
  assert.equal(compare([...books,ledger(prev,20,30)],d,day=>day===prev).size,0)
})
