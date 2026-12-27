'use strict'
const test=require('node:test')
const assert=require('node:assert/strict')
global.self=global
require('../public/flow-summary.js')
const build=FlowSummary.build
const ym='2026-12',t='2026-12-29',u='2026-12-30',first='2027-01-01'
const off=d=>![t,u,first].includes(d)
const entry=(date,income,expense,opening=0)=>({date,income,expense,opening,closing:opening+income-expense,issues:[]})
const book=(g,k,records,medical=[])=>({id:g+'/'+k,g,k,records,medical})
const daily=[entry(t,100,25,50),entry(u,220,60,125)]
const sum={...entry(ym,320,85,50),days:daily}
test('ledger is the sole source of totals, each business has its own row',()=>{
  const books=[book(2,'ledger',[...daily].reverse()),book(2,'monthly',[sum]),book(2,'report',daily),book(1,'ledger',[sum])]
  const before=JSON.stringify(books)
  const [a,b,c]=build([ym],books,off,u)
  assert.deepEqual(a,{g:2,ym,income:320,expense:85,opening:50,closing:285,count:2,issues:[],advice:[]})
  assert.deepEqual(b,{...a,g:1})
  assert.equal(c.g,3)
  assert.equal(c.income,null)
  assert.equal(c.count,0)
  assert.match(c.issues.join(' '),/없음/)
  assert.equal(JSON.stringify(books),before)
})
test('medical-only applies solely to same-day report income, never expenses or monthly books',()=>{
  const books=[
    book(2,'ledger',[{...daily[0],bankCare:50},{...daily[1],bankCare:30}],[t,u]),
    book(2,'report',[entry(t,50,50),entry(u,150,60)]),
    book(2,'monthly',[{...sum,days:[entry(t,50,25),entry(u,270,60)]}])
  ]
  const [r]=build([ym],books,off,u)
  assert.match(r.advice.join(' '),/병원비만.*29일/)
  const report=r.issues.filter(m=>m.startsWith('일일보고서 수입')).join(' ')
  assert.match(report,/30일/)
  assert.doesNotMatch(report,/29일/)
  assert.match(r.issues.join(' '),/일일보고서 지출.*29일/)
  assert.match(r.issues.join(' '),/월간 수입지출내역 수입.*29~30일/)
})
test('duplicates are held, gaps grouped, workday exceptions and future days respected',()=>{
  const books=[book(2,'ledger',[...daily,daily[0]]),book(2,'monthly',[sum,sum]),book(3,'ledger',[sum,sum])]
  const [r,,b]=build([ym],books,d=>d<ym+'-25'||d===ym+'-28',u)
  assert.equal(r.income,null)
  assert.equal(r.count,1)
  assert.match(r.issues.join(' '),/경리일보 중복.*29일/)
  assert.match(r.issues.join(' '),/월간 수입지출내역 중복/)
  assert.match(r.issues.join(' '),/경리일보 누락 · 25~27일/)
  assert.doesNotMatch(r.issues.join(' '),/28일|31일/)
  assert.equal(b.expense,null)
  assert.match(b.issues.join(' '),/중복/)
})
test('annual transfer check crosses year boundaries, skipping absent months',()=>{
  const jan=entry('2027-01',300,200,100)
  const books=[book(2,'ledger',[...daily,entry(first,50,20,100)]),book(3,'ledger',[sum,jan]),book(1,'ledger',[{...sum,date:'2026-11'},jan])]
  const list=build(['2026-11',ym,'2027-01'],books,off,first)
  assert.equal(list.length,9)
  assert.match(list[6].issues.join(' '),/전월 마감 잔액/)
  assert.doesNotMatch(list[7].issues.join(' '),/전월 마감 잔액/)
  assert.match(list[8].issues.join(' '),/전월 마감 잔액/)
  assert.equal(list[6].income,50)
})
test('cutoff excludes reconciled future rows and stale periods never count as zero',()=>{
  const stale={...sum,income:null,expense:null,days:[],issues:['다른 달 거래 4건 제외']}
  const [a,b,c,next]=build([ym,'2027-01'],[book(2,'ledger',daily),book(2,'report',daily),book(2,'monthly',[sum]),book(1,'ledger',[sum]),book(3,'ledger',[stale])],off,t)
  assert.equal(a.income,100)
  assert.equal(a.expense,25)
  assert.deepEqual(a.issues,[])
  assert.equal(b.income,100)
  assert.equal(b.closing,null)
  assert.equal(c.income,null)
  assert.equal(c.opening,null)
  assert.equal(c.closing,null)
  assert.equal(next.count,0)
  assert.deepEqual(next.issues,[])
  assert.ok(next.advice.length)
})
