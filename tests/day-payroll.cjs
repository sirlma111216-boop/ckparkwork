'use strict'
const test=require('node:test'),assert=require('node:assert/strict')
global.self=global
global.XLSX=require('../public/vendor/xlsx.full.min.js')
global.FormDrivers={}
for(const file of ['forms-pay','day-sales','day-payroll'])require('../public/'+file+'.js')
function book(fields){
  const s={'!ref':'A1:P15'}
  for(const [a,v] of Object.entries(fields))s[a]={v,t:typeof v==='number'?'n':'s'}
  return {SheetNames:['자료'],Sheets:{자료:s}}
}
function run(pay={},tax={},empty=false){
  const wb=book({H1:'2026년 12월분 급여대장',H3:'[귀속:2026년 12월] [지급:2027년 01월 05일]',
    A6:'사번',B6:'성명',N6:'소득세',O6:'지방소득세',I8:'지급합계',O7:'공제합계',O8:'차인지급액',
    A9:'T01',B9:'가상직원',C9:10000,I11:10000,N9:100,O9:10,O10:110,O11:9890,
    A12:'총계',I14:10000,N12:100,O12:10,O13:110,O14:9890,...pay})
  const target=book({A2:'2027년 01월 10일',A5:'12월귀속 원천세',B7:'근로소득',C8:'인원수',D8:'총급여액',E8:'소득세',F8:'주민세',
    C9:1,E9:100,F9:10,...tax})
  const out={notes:[],issues:[]}
  DayPayroll.check(out,wb,empty?[]:[target],'2026-12','2027-01-05')
  return {out,pay:DayPayroll.scan(wb),tax:DayPayroll.scan(target)}
}
test('December wages stay linked across the January payment and filing dates without publishing employee data',()=>{
  const result=run()
  assert.deepEqual(result.out.issues,[])
  assert.equal(result.pay[0].ym,'2026-12')
  assert.equal(result.tax[0].ym,'2026-12')
  assert.equal(result.tax[0].date,'2027-01-10')
  assert.doesNotMatch(JSON.stringify(result),/T01|가상직원|9890/)
})
test('separate wage total, deduction and tax controls flag differences and missing files',()=>{
  assert.match(run({O11:9891}).out.issues.join(' '),/9행/)
  assert.match(run({C9:9999}).out.issues.join(' '),/9행/)
  assert.match(run({O13:111}).out.issues.join(' '),/공제액/)
  for(const key of ['E9','F9','C9'])assert.match(run({},{[key]:777}).out.issues.join(' '),new RegExp(key))
  assert.match(run({},{},true).out.issues.join(' '),/찾지 못/)
})
