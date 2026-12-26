// node --test tests/forms-fees.cjs. No real documents, browser or network.
'use strict'
const {test}=require('node:test')
const assert=require('node:assert/strict')
const {readFileSync}=require('node:fs')
const {join}=require('node:path')
const vm=require('node:vm')
const XLSX=require('../public/vendor/xlsx.full.min.js')
const self={FormDrivers:{}}
vm.runInNewContext(readFileSync(join(__dirname,'../public/forms-fees.js'),'utf8'),{XLSX,self})

function sample(){
  const make=(name,items)=>{
    const cells={}
    for(const [k,v] of Object.entries(items)){
      if(typeof v==='number')cells[k]={t:'n',v}
      else if(v.startsWith('='))cells[k]={t:'n',f:v.slice(1),v:-999} // stale cache
      else cells[k]={t:'s',v}
    }
    return {SheetNames:[name],Sheets:{[name]:cells}}
  }
  const month='2032년 02월 01일 ~ 2032년 02월 29일'
  const summary=make('부과',{
    A3:'2032년 02월',A52:month,A66:month,B105:month,S4:'금월 부과액',D7:'장기수선충당금',
    A23:'합계',S23:'=SUM(S5:X22)-S21',S21:50,S8:'=L55',S10:'=ROUND(S8*10%,-1)',
    G55:3,G56:2,G68:1,I35:25,L55:1000,M62:'=L55/G55'
  })
  const details=make('명세',{
    A1:'2월분 관리비',A3:month,C5:'면적',L6:'장기수선충당금',V6:'부가세',AA5:'총납부금액',A12:'소계',
    U8:388,U9:12,U10:575,U11:25,V8:'=ROUNDDOWN(SUM(U8:U9)*10%,-1)',V10:'=ROUND(SUM(U10:U11)*10%,-1)',
    V12:'=SUM(V8,V10)',R8:'=SUM(F8:Q9)',R10:'=SUM(F10:Q11)',
    Y8:'=U8+U9+V8',Y10:'=U10+U11+V10',Z8:'=R8+Y8',Z10:'=R10+Y10',
    Z12:'=ROUND(SUM(Z8,Z10),0)',AA8:'=ROUNDDOWN(Z8,-1)',AA10:'=ROUNDUP(Z10,-1)',
    AA12:'=AA8+AA10',F29:1
  })
  function run(kind='feeTotal',edits={},extra={}){
    const wb=kind==='feeTotal'?summary:details
    const sources=kind==='feeTotal'?{feeDetail:[details]}:{feeTotal:[summary]}
    const value=(s,a)=>Object.hasOwn(edits,a)?edits[a]:wb.Sheets[s][a]?.v
    const cell=(s,a,type,suggest)=>({sheet:s,addr:a,type,suggest})
    const data=self.FormDrivers.fees({kind,wb,sources,sheet:'',value,cell,ym:'2032-02',...extra})
    const cols=data.sections.flatMap(s=>s.rows.flat()).filter(c=>c?.addr)
    const stat=i=>Number(data.stats[i][1].replaceAll(',',''))
    return {...data,cols,stat}
  }
  return {run,summary,details}
}

test('fee comparison calculates original adjustments, excludes repairs and preserves formula cells',()=>{
  const {run,summary,details}=sample()
  const before=JSON.stringify({summary,details})
  const base=run()
  assert.equal(base.stat(0),1100)
  assert.equal(base.stat(1),1100)
  assert.equal(base.stat(2),0)
  assert.equal(base.stat(3),1100)
  const revised=run('feeTotal',{L55:1500})
  assert.equal(revised.stat(0),1650)
  assert.equal(revised.stat(2),-550)
  assert.ok(revised.issues.some(s=>s.includes('차이')))
  for(const view of [base,run('feeDetail')]){
    const wb=view===base?summary:details
    assert.ok(view.cols.length)
    assert.ok(view.cols.every(c=>!wb.Sheets[c.sheet][c.addr]?.f))
  }
  assert.equal(JSON.stringify({summary,details}),before)
})

test('suggests rounded rates only for matching full months and separates VAT adjustments',()=>{
  const {run,details}=sample()
  const suggested=r=>r.cols.find(c=>c.addr==='F29').suggest
  assert.equal(suggested(run('feeDetail')),333.33)
  const partial=run('feeDetail',{A3:'2032.02.01 ~ 2032.02.15'})
  assert.equal(suggested(partial),undefined)
  assert.ok(partial.issues.some(s=>s.includes('일할')))
  assert.equal(partial.cols.find(c=>c.addr==='A3').suggest,undefined)
  const wrong=run('feeDetail',{A3:'2032.02.01 ~ 2032.02.31'})
  assert.ok(wrong.issues.some(s=>s.includes('달력에 없는')))
  assert.equal(wrong.cols.find(c=>c.addr==='A3').suggest,'2032.02.01 ~ 2032.02.29')
  details.Sheets['명세'].V10.f+='-1'
  assert.ok(run('feeDetail').issues.some(s=>s.includes('V10')))
})

test('ambiguous files, unsupported formulas, cycles and unrelated schemas never yield guessed totals',()=>{
  const {run,summary,details}=sample()
  const many=run('feeTotal',{}, {sources:{feeDetail:[details,details]}})
  assert.ok(many.issues.some(s=>s.includes('한 개')))
  for(const f of ['DUMMY(1)','S23','S8/0','SUM(A1:XFD999999)']){
    summary.Sheets['부과'].S23.f=f
    const result=run()
    assert.equal(result.stats[0][1],'확인 필요')
    assert.ok(result.issues.some(s=>s.includes('해석할 수 없')))
  }
  delete summary.Sheets['부과'].S4
  assert.equal(run().sections.length,0)
})
