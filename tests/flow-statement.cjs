'use strict'
const test=require('node:test')
const assert=require('node:assert/strict')
global.self=global
require('../public/flow-statement.js')
const warnings=['기초 잔액과 수입·지출을 반영한 마감 잔액 불일치','계좌별 기초 잔액 합계 불일치']
function sample(date,open,stale){
  const f=(v,f)=>({t:'n',v,f})
  const row={
    A5:'현금 (1)',A6:'TEST_ACCOUNT_A',A7:'TEST_ACCOUNT_B',A8:'예금계',A9:'가용 현금',
    D5:100,D6:open-200,D7:100,D8:stale-100,D9:stale,
    E6:120,F6:20,E7:20,F7:20,E9:140,F9:40,
    G5:f(100,'D5+E5-F5'),G6:f(open-100,'D6-F6+E6'),G7:f(100,'D7+E7-F7'),
    G8:f(open,'SUM(G6:G7)'),G9:f(open+100,'G5+G8')
  }
  const s=Object.fromEntries(Object.entries(row).map(([k,v])=>[k,typeof v==='object'?v:
    {t:typeof v==='number'?'n':'s',v}]))
  // Both accounts include a matched internal movement of 20.
  const rec={date,opening:stale,closing:open+100,income:120,expense:20,issues:stale===open?[]:[...warnings]}
  return {s,rec}
}
function pair(mutate=()=>{}){
  const a=sample('2026-12-31',500,500),b=sample('2027-01-04',600,540)
  mutate(a,b)
  const before=structuredClone(b.s)
  FlowStatement.ledger(a.s,a.rec,9)
  FlowStatement.ledger(b.s,b.rec,9)
  const changed=FlowStatement.carry(a.rec,b.rec)
  assert.deepEqual(b.s,before)
  assert.doesNotMatch(JSON.stringify([a.rec,b.rec]),/TEST_ACCOUNT/)
  return {a:a.rec,b:b.rec,changed}
}
test('a stale literal opening subtotal can be reconstructed only from independently reconciled accounts',()=>{
  const {a,b,changed}=pair()
  assert.equal(changed,true)
  assert.equal(b.opening,600)
  assert.equal(b.closing,700)
  assert.deepEqual(b.issues,[])
  assert.match(b.advice.join(),/원본 기초 잔액 합계 불일치/)
  assert.equal(FlowStatement.carry(a,b),false)
  assert.equal(b.advice.length,1)
})
test('ambiguous dates, different accounts, unresolved source issues and formula changes keep the original discrepancy',()=>{
  for(const mutation of [
    (a,b)=>{b.rec.date=a.rec.date},
    (a,b)=>{b.rec.date='2027-02-01'},
    (a,b)=>{b.s.A6.v='TEST_ACCOUNT_C'},
    (a,b)=>{b.s.A7.v=b.s.A6.v},
    (a,b)=>{b.s.D6.v--;b.s.D7.v++;b.s.G6.v--;b.s.G7.v++},
    (a,b)=>{a.rec.issues.push('계좌 대체 입금·출금 불일치')},
    (a,b)=>{b.rec.issues.push('수입 합계 불일치')},
    (a,b)=>{b.s.G8.f='SUM(G7:G7)'},
    (a,b)=>{b.s.D9.f='D5+D8'},
    (a,b)=>{b.s.G5.f='D5+F5-E5'},
    (a,b)=>{b.s.E6.v++},
    (a,b)=>{b.s.D8.v--},
    (a,b)=>{b.rec.expense++},
    (a,b)=>{b.s.D6.t='e'}
  ]){
    const {b,changed}=pair(mutation)
    assert.equal(changed,false,String(mutation))
    assert.equal(b.opening,540)
    assert.equal(b.advice,undefined)
    assert.ok(warnings.every(m=>b.issues.includes(m)))
  }
})
