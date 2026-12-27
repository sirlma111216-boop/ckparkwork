'use strict'
// All source workbooks are synthetic and in memory. Exercise the worker's
// real readers and fee calculator, including privacy of the folder index.
const test=require('node:test'),assert=require('node:assert/strict')
global.self=global
global.XLSX=require('../public/vendor/xlsx.full.min.js')
global.FormDrivers={}
for(const key of ['excel-match','flow-source','flow-office','forms-fees','day-bank','day-sales','day-facts'])require('../public/'+key+'.js')
const day='2026-12-29',ym=day.slice(0,7),serial=Date.parse(day)/86400000+25569
const f=(formula,v=0)=>({t:'n',f:formula,v})
const book=(items,tab='자료',hidden=0)=>({
  SheetNames:[tab],Workbook:{Sheets:[{Hidden:hidden}]},
  Sheets:{[tab]:Object.fromEntries(Object.entries(items).map(([k,v])=>[k,typeof v==='object'?v:{t:typeof v==='number'?'n':'s',v}]))}
})
function verify(job,wb,ledger,peer){
  const before=JSON.stringify([job,wb,ledger,peer])
  const out=DayFacts.verify({day,ym,g:2,...job},wb,ledger,peer)
  assert.equal(JSON.stringify([job,wb,ledger,peer]),before)
  assert.doesNotMatch(JSON.stringify(out),/가상상점|가상입금자|가상수납자|비공개메모|PRIVATE_/)
  return out
}
const card={B1:'카드번호',E1:'이용 일자',F1:'청구금액',G1:'가맹점명',E2:serial+0.25,F2:370,G2:'가상상점'}
const expense={B4:'지출일',C4:'거래처',E4:'금액',B5:day,C5:'가상상점',E5:370}
const sales={A1:'구분',B1:'전표일자',C1:'번호',D1:'거래처',E1:'사업자(주민)번호',F1:'품명',G1:'공급가액',H1:'부가세',I1:'합계',
  A2:'매입',B2:day,D2:'가상상점',G2:300,H2:30,I2:330}
const bank={A3:'예금주 : 상가',A4:'계좌번호 : 000-000000-00001',B7:'거래일시',D7:'의뢰인/수취인',F7:'입금',G7:'출금',H7:'잔액',B8:day,G8:330}
const site=(extra={},tab='2026.12')=>book({
  A2:'상가 경리일보',K6:'수입',O6:'지출',A8:'하나은행',AI8:'000-000000-00001',
  A12:'2. 수입내역',C13:'날짜',S13:'금액',S20:f('SUM(S14:V19)'),
  A22:'3. 지출내역',C23:'날짜',S23:'금액',A24:'하나',C24:serial,W24:'가상상점',S24:330,S27:f('SUM(S24:V26)',330),...extra
},tab)
const hospital=(extra={},hidden=0)=>book({
  D3:serial,E4:'수입',F4:'지출',A18:'2. 수입내역',G19:'금액',G24:f('SUM(G20:G23)'),G27:f('SUM(G25:G26)'),
  A28:'3. 지출내역',D29:'업체명',G29:'금액',D30:'가상상점',G30:370,
  A33:'예금지출 계',G33:f('SUM(G30:G32)',370),G36:f('SUM(G34:G35)'),...extra
},'12.29',hidden)
test('index contains shape flags only and excludes hidden tabs and other business areas',()=>{
  for(const [src,key] of [[card,'card'],[expense,'expense'],[sales,'sales'],[bank,'bank']]){
    const wb=book({...src,Z1:'PRIVATE_marker'})
    assert.deepEqual(DayFacts.index(wb,{g:1}),{[key]:true})
    assert.deepEqual(DayFacts.index(wb,{g:3}),{[key]:true})
    assert.deepEqual(DayFacts.index(book(src,'숨김',2),{g:1}),{})
    if(['bank','sales'].includes(key))assert.deepEqual(DayFacts.index(wb,{g:2}),{})
  }
  assert.deepEqual(DayFacts.index(book({B3:'지출일',C3:'거래처',E3:'금액'}),{g:2}),{expense:true})
  assert.deepEqual(DayFacts.index(book({B1:'카드번호',E1:'이용일자'}),{g:2}),{})
})
test('linked cells require visible sheet, value, type, error status and original formula',()=>{
  const checks=[{sheet:'자료',addr:'A1',raw:0},{sheet:'자료',addr:'B2',raw:370,formula:'SUM(A1:A2)'},{sheet:'자료',addr:'C3',raw:'비공개메모'}]
  const src={A1:0,B2:f('SUM(A1:A2)',370),C3:'비공개메모'}
  const ok=verify({checks},book(src))
  assert.ok(ok.active&&ok.notes.length&&!ok.issues.length)
  for(const [a,value] of [['A1','0'],['A1',f('0')],['A1',{t:'n',F:'A1:A3',v:0}],['A1',{t:'e',v:0}],['B2',370],['B2',f('SUM(A1:A3)',370)],['B2',f('SUM(A1:A2)',371)],['C3','변경']]){
    assert.match(verify({checks},book({...src,[a]:value})).issues.join(' '),new RegExp(a))
  }
  for(const wb of [book({}),book(src,'다른시트'),book(src,'자료',1)])assert.ok(verify({checks},wb).issues.length)
  assert.equal(verify({},book(src)).active,false)
})
test('hospital cash compares care and medical separately on the collection day',()=>{
  const cash=(d=serial,med=80)=>({SheetNames:['현금'],Sheets:{현금:XLSX.utils.aoa_to_sheet([
    ['날짜','양방현금','한방현금','진료비합계','간병비현금'],[d,50,30,med,20]
  ])}})
  const job={k:'cash',office:{cash:[{date:'2026-12-28',med:1,care:2},{date:day,med:80,care:20}]}}
  const valid=verify(job,cash())
  assert.ok(valid.active&&valid.notes.length&&!valid.issues.length)
  assert.deepEqual(verify({...job,k:'receipt'},cash()),valid)
  assert.equal(verify(job,cash(serial-1)).active,false)
  assert.ok(verify(job,cash(serial,79)).issues.length)
  assert.ok(verify({k:'cash'},cash()).issues.length)
  assert.ok(verify({k:'cash',office:{cash:[{date:day,med:70,care:30}]}},cash()).issues.length)
})
test('hospital bank evidence checks both component totals and the settlement date',()=>{
  const heads=['입금일','','입금액','입금자','환자명','구분','병원비','간병비','마감일',...Array(7).fill(''),
    '입금일','입금자','환자명','구분','외래정산','중간정산','중도금','퇴원정산','병원비총계','간병비','총계']
  const data=(close,total)=>({SheetNames:['국민'],Sheets:{국민:XLSX.utils.aoa_to_sheet([heads,
    [serial,'',110,'가상입금자','가상수납자','계좌',90,20,close,...Array(7).fill(''),serial,'가상입금자','가상수납자','계좌',0,90,0,0,90,20,total]])}})
  const job={k:'bank',office:{bank:90,care:20}}
  const out=verify(job,data(serial,110))
  assert.ok(out.active&&out.notes.length&&!out.issues.length)
  assert.ok(verify(job,data(serial-1,110)).issues.length)
  assert.ok(verify(job,data(serial,111)).issues.length)
  assert.ok(verify({...job,office:{bank:95,care:15}},data(serial,110)).issues.length)
})
test('a matching saved value never masks missing evidence and a matched card cannot waive an edited cell',()=>{
  const src=book({...card,Z1:'비공개메모'}),job={audit:{card:true},checks:[{sheet:'자료',addr:'Z1',raw:'비공개메모'}]}
  const changed=verify(job,src,hospital({G30:371}))
  assert.ok(changed.active&&changed.notes.length&&changed.issues.length)
  assert.doesNotMatch(changed.issues.join(' '),/Z1/)
  const edited=verify({...job,checks:[{sheet:'자료',addr:'Z1',raw:'수정'}]},src,hospital())
  assert.ok(edited.active&&edited.notes.length)
  assert.match(edited.issues.join(' '),/Z1/)
})
test('bank and vendor voucher audits require a recognized schema and a matching posting',()=>{
  for(const [key,source] of [['bank',bank],['sales',sales]]){
    const job={g:1,audit:{[key]:true}}
    const out=verify(job,book(source),site())
    assert.ok(out.active&&out.notes.length&&!out.issues.length,JSON.stringify(out))
    assert.ok(verify(job,book(source),site({S24:331})).issues.length)
    assert.ok(verify(job,book({}),site()).issues.length)
  }
  assert.ok(verify({g:1,audit:{sales:true}},book(sales),site({W24:'다른상점'})).issues.length)
})
test('card and vendor spending require date, amount and vendor, one match per line',()=>{
  for(const [key,src] of [['card',card],['expense',expense]]){
    const job={audit:{[key]:true}}
    const out=verify(job,book(src),hospital())
    assert.ok(out.active&&out.notes.length&&!out.issues.length)
    for(const ledger of [undefined,hospital({D3:serial+1}),hospital({G30:371}),hospital({D30:'가상상점본점'}),hospital({G30:f('370',370)}),
      hospital({D31:'가상상점',G31:370}),hospital({},1)])assert.ok(verify(job,book(src),ledger).issues.length)
    assert.equal(verify(job,book(src,'숨김',1),hospital()).active,false)
  }
  const job={audit:{expense:true}}
  assert.ok(verify(job,book({...expense,B6:day,C6:'가상상점',E6:370}),hospital()).issues.length)
  assert.equal(verify(job,book({...expense,B5:serial-1}),hospital()).active,false)
  const legacy=book({...expense,B5:serial-1462})
  legacy.Workbook.WBProps={date1904:true}
  assert.ok(verify(job,legacy,hospital()).active)
  for(const g of [1,3]){
    const A2=g===1?'상가 경리일보':'아키디컬 경리일보'
    const out=verify({...job,g},book(expense),site({A2,S24:370}))
    assert.ok(out.active&&out.notes.length&&!out.issues.length)
    assert.ok(verify({...job,g},book(expense),site({A2,S24:370,C24:serial-1})).issues.length)
  }
})
test('a transfer below the expense subtotal cannot stand in for a purchase',()=>{
  const ledger=hospital({G30:0,D34:'가상상점',G34:370,G36:f('SUM(G34:G35)',370)})
  assert.ok(verify({audit:{expense:true}},book(expense),ledger).issues.length)
})
test('a hospital expense description cannot override the actual vendor column',()=>{
  const ledger=hospital({D30:'다른가맹점',E30:'가상상점'})
  assert.ok(verify({audit:{card:true}},book(card),ledger).issues.length)
})
test('a stale formula cache in the source is not proof of payment',()=>{
  const source=book({...expense,E5:f('10+1',370)})
  assert.ok(verify({audit:{expense:true}},source,hospital()).issues.length)
})
test('a duplicate-like tab name cannot stand in for the monthly ledger',()=>{
  const ledger=site({S24:370},'2026.12 사본')
  assert.ok(verify({g:1,audit:{expense:true}},book(expense),ledger).issues.length)
})
test('exact hyphenated year-month tabs are valid',()=>{
  const out=verify({g:1,audit:{expense:true}},book(expense),site({S24:370},'2026-12'))
  assert.ok(out.active&&out.notes.length&&!out.issues.length)
})
test('a local timestamp on the card statement counts towards the selected date',()=>{
  for(const value of [day+' 10:00:00',day+'T10:00:00']){
    const out=verify({audit:{card:true}},book({...card,E2:value}),hospital())
    assert.ok(out.active&&out.notes.length&&!out.issues.length)
  }
})
test('fee comparison recalculates both workbooks and ignores stale cached formula amounts',()=>{
  const month='2026년 12월 01일 ~ 2026년 12월 31일'
  const summary=n=>book({A3:'2026년 12월',A52:month,A66:month,B105:month,S4:'금월 부과액',D7:'장기수선충당금',A23:'합계',
    S23:f('SUM(S5:X22)-S21',-1),S21:10,S8:f('L55',-1),G55:3,G56:2,G68:1,I35:25,L55:n},'부과')
  const detail=book({A1:'12월분 관리비',A3:month,C5:'면적',L6:'장기수선충당금',V6:'부가세',AA5:'총납부금액',A12:'소계',
    R8:60,R10:40,Z8:60,Z10:40,Z12:f('SUM(Z8,Z10)',-1),AA8:60,AA10:40,AA12:f('AA8+AA10',-1)},'명세')
  const job={k:'feeTotal',g:1}
  const base=verify(job,summary(100),null,detail)
  assert.ok(base.active)
  assert.match(base.notes.join(' '),/총괄 부과액 100원.*점포별 합계 100원.*0원/)
  assert.deepEqual(base.issues,[])
  assert.match(verify(job,summary(115),null,detail).issues.join(' '),/15원/)
  assert.ok(verify(job,summary(100),null,book({})).issues.length)
})
