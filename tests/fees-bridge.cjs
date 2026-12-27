// A small synthetic invoice, with stale cached formula values by design.
'use strict'
const test=require('node:test')
const assert=require('node:assert/strict')
global.self=global
global.XLSX=require('../public/vendor/xlsx.full.min.js')
global.FormDrivers={}
require('../public/forms-fees.js')

function example({total={},detail={},reverse=false}={}){
  function make(sheet,fields){
    const cells={}
    for(const [a,v] of Object.entries(fields)){
      if(v===null)continue
      cells[a]=typeof v==='number'?{t:'n',v}:v.startsWith('=')?{t:'n',f:v.slice(1),v:-999}:{t:'s',v}
    }
    return {SheetNames:[sheet],Sheets:{[sheet]:cells}}
  }
  const month='2030년 11월 01일 ~ 2030년 11월 30일'
  const summary=make('총괄',{
    A3:'2030년 11월',A52:month,A66:month,B105:month,S4:'금월 부과액',D7:'장기수선충당금',
    A23:'합계',S5:1600,S8:1500,S9:500,S10:196,S11:53,S12:100,S23:'=SUM(S5:X22)-S21',
    G55:1,G56:2,G68:3,I35:4,...total
  })
  const schedule=make('상세',{
    A1:'11월 관리비',A3:month,C5:'면적',L6:'장기수선충당금',V6:'부가세',AA5:'총납부금액',A12:'소계',
    F8:740,F10:310,F12:'=SUM(F8:F11)',R8:'=F8',R10:'=F10',
    U8:700,U9:300,U10:800,U11:200,U12:'=ROUND(SUM(U8,U10),0)',U13:'=SUM(U9,U11)',
    V8:'=ROUNDDOWN(SUM(U8:U9)*10%,-1)',V10:'=ROUND(SUM(U10:U11)*10%,-1)',
    V9:'=SUM(U8:U9,V8)',V11:'=U10+U11+V10',V12:'=ROUND(SUM(V8,V10),0)-4',
    W8:30,W10:33,W12:'=ROUND(SUM(W8,W10),0)',X10:2010,X12:'=X10',
    Y8:'=ROUND(SUM(V9,W8:X9),0)',Y10:'=(ROUNDDOWN((V11+W10+X10),-1))',
    Z8:'=SUM(R8,T8,Y8)',Z10:'=R10+T10+Y10',Z12:'=ROUND(SUM(Z8,Z10),0)',...detail
  })
  const wb=reverse?schedule:summary
  return FormDrivers.fees({
    wb,kind:reverse?'feeDetail':'feeTotal',ym:'2030-11',cell:()=>({}),
    value:(s,a)=>wb.Sheets[s]?.[a]?.v,sources:reverse?{feeTotal:[summary]}:{feeDetail:[schedule]}
  })
}
const rows=model=>model.sections.find(s=>s.title==='부과액 차이의 원인')?.rows
const amount=r=>Number(r[2].replace(/[,원]/g,''))
test('both views reconcile the difference once, separating VAT display from actual invoice rounding',()=>{
  const current=example()
  const reversed=example({reverse:true})
  assert.deepEqual(rows(current),rows(reversed))
  assert.deepEqual(current.reconciliation,reversed.reconciliation)
  const parts=rows(current).map(amount)
  assert.deepEqual(parts,[-550,10,1910,4,-3,1371])
  assert.equal(parts.slice(0,-1).reduce((a,b)=>a+b),parts.at(-1))
  assert.match(current.reconciliation.join(' '),/V8 \+ V10 − V12/)
  assert.match(current.reconciliation.join(' '),/Y10/)
  assert.ok(current.issues.some(s=>s.includes('1,371')))
})
test('repair exclusion, VAT adjustments and nonstandard electricity formulas are not counted twice',()=>{
  const repair=example({total:{S21:50}})
  assert.equal(rows(repair).at(-1)[2],'+1,371원')
  assert.equal(rows(repair).slice(0,-1).reduce((s,r)=>s+amount(r),0),1371)
  const other=example({detail:{Y10:'=U10+U11+V10+W10+X10'}})
  assert.doesNotMatch(other.reconciliation.join(' '),/절사/)
  assert.equal(amount(rows(other).at(-1)),1374)
  const negative=example({total:{S5:5000}})
  assert.ok(negative.issues.some(s=>s.includes('적습니다')))
  assert.equal(amount(rows(negative).at(-1)),-2029)
})
test('a missing or unsupported formula does not yield an invented explanation',()=>{
  for(const detail of [{Z10:null},{Z12:'=Z12'},{F12:'=INVALID(1)'}]){
    const model=example({detail})
    assert.equal(rows(model),undefined)
    assert.match(model.reconciliation.join(' '),/미확인/)
  }
  for(const model of [example({total:{S23:null}}),example({detail:{Z12:null}})]){
    assert.equal(model.stats[2][1],'확인 필요')
    assert.equal(rows(model),undefined)
  }
})
