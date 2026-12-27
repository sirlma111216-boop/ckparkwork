'use strict'
const test=require('node:test'),assert=require('node:assert/strict'),vm=require('node:vm'),fs=require('node:fs')
global.self=global
require('../public/flow-audit.js')
const {inspect}=FlowAudit
const view=vm.runInNewContext(fs.readFileSync('public/flow-review.js','utf8')+'\nFlowReview',{today:'2026-12-31',off:()=>false})
const sheet=d=>({E5:{v:d},B2:{v:'총무과 일일보고서'},B4:{v:'수입'},C6:{v:'총계'},D4:{v:60},D6:{v:60,f:'SUM(D4:D5)'},
  B7:{v:'지출'},C9:{v:'총계'},D7:{v:20},D9:{v:20,f:'SUM(D7:D8)'},B11:{v:'기타'},'!merges':[{s:{r:6,c:1},e:{r:8,c:1}}]})
const inspectRows=o=>inspect({SheetNames:Object.keys(o),Sheets:o},'report',2)
test('copied report date is visible only with corroborating tab, always flagged',()=>{
  const s=sheet('2026-02-25')
  assert.equal(inspectRows({'02.26':s}).length,0)
  const r=inspectRows({'02.25':s,'02.26':s})
  assert.equal(r.length,2)
  assert.equal(r[1].date,'2026-02-26')
  assert.match(r[1].issues.join(' '),/E5/)
  assert.equal(s.E5.v,'2026-02-25')
})
test('adjacent matching layouts support missing totals and titles, never infer on one unsupported sheet',()=>{
  const a=sheet('2026-02-24'),b=sheet('2026-02-25')
  delete a.C9;delete a.D9;delete b.B2
  const items={'02.24':a,'02.25':b}
  const initial=inspectRows(items)
  assert.equal(initial.length,1);assert.equal(initial[0].expense,null)
  const r=inspectRows({...items,'02.23':sheet('2026-02-23'),'02.26':sheet('2026-02-26')})
  assert.equal(r.length,4);assert.equal(r[1].expense,20);assert.equal(r[2].income,60)
  assert.ok(r[1].advice.length&&r[2].advice.length)
})
test('only uniquely matched empty days can be offered for recovery',()=>{
  const line={ym:'2026-12',g:2},record={date:'2026-12-30',income:25,expense:13}
  const ledger={g:2,k:'ledger',records:[record]},month={g:2,k:'monthly',records:[{date:'2026-12',days:[],issues:[]}]}
  const check=(...books)=>view.analyze({books},line).recover
  assert.equal(check(ledger,month),true)
  assert.equal(check(ledger,month,month),false)
  assert.equal(check(ledger,ledger,month),false)
  month.records[0].days.push({...record,expense:0})
  assert.equal(check(ledger,month),false)
})
