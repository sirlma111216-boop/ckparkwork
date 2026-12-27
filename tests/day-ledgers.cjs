'use strict'
const assert=require('node:assert/strict')
global.self=global
require('../public/day-ledgers.js')
const make=(cells,n='원장')=>({SheetNames:[n],Sheets:{[n]:Object.fromEntries(
  Object.entries(cells).map(([a,v])=>[a,{v,t:typeof v==='number'?'n':'s'}]))}})
const journal={
  D2:'2025.01.01 ~ 2025.12.31',A4:'날짜',B4:'적 요 란',E4:'차 변',F4:'대 변',G4:'잔 액',
  B5:'전기이월',F5:600,G5:600,A6:'12-03',D6:'개인자료',E6:200,G6:400,A7:'12-03',F7:350,G7:750,
  B8:'[ 월 계 ]',E8:200,F8:350,B9:'[ 누 계 ]',E9:200,F9:950
}
const check=(data,day='2025-12-03',hint)=>DayLedgers.check(make(data),null,day,3,hint)
function ok(r){
  assert(r.active)
  assert(r.notes.some(x=>x.includes('검산 일치')))
  assert.equal(r.issues.length,1)
  assert(r.issues[0].includes('직접 대조'))
  assert.doesNotMatch(JSON.stringify(r),/개인자료|950|750/)
}
assert(DayLedgers.scan(make(journal)))
assert(!DayLedgers.scan(make({A1:'일자',B1:'적요',D1:'금액'})))
ok(check(journal))
assert(!check(journal,'2026-12-03',2026).active)
assert(!check(journal,'2025-12-04').active)
for(const addr of ['G5','G6','E8','F9']){
  const bad=check({...journal,[addr]:journal[addr]+1})
  assert(bad.issues.some(x=>x.includes(addr)))
  assert(!bad.notes.some(x=>x.includes('검산 일치')))
}
const short={
  A1:'일자',B1:'적요',C1:'거래처',D1:'차변',E1:'대변',F1:'잔액',
  A2:'12-03',D2:40,F2:40,A3:'12-03',E3:10,F3:30,
  B4:'월계',D4:40,E4:10,B5:'누계',D5:40,E5:10
}
ok(check(short,undefined,2025))
assert(check(short).issues.some(x=>x.includes('연도 미확인')))
assert(!check(short,undefined,2024).active)
const older={
  A3:'구분',B3:'거래일자',C3:'입금',D3:'출금',A4:'2007년',B4:'6월 22일',C4:10,
  B5:'6월 23일',D5:2,A6:'계',C6:10,D6:2,A7:'2008년',B7:'6월 22일',C7:30,A8:'계',C8:30
}
ok(check(older,'2007-06-22'))
ok(check(older,'2008-06-22'))
assert(!check(older,'2026-06-22').active)
assert(check({...older,C6:8},'2007-06-22').issues.some(x=>x.includes('C6')))
const carried=make(older)
carried.Sheets['원장'].C6={f:'SUM(C4:C5)',v:10,t:'n'}
carried.Sheets['원장'].C8={f:'C6+C7',v:40,t:'n'}
ok(DayLedgers.check(carried,null,'2008-06-22',1))
carried.Sheets['원장'].C4.v++
assert(DayLedgers.check(carried,null,'2008-06-22',1).issues.some(x=>x.includes('C8')))
console.log('day-ledgers: dates, balances, opening, monthly and cumulative totals, manual review and privacy passed')
