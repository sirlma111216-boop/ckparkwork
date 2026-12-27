// Matched synthetic books. Deliberately reuse a sheet name across both files.
'use strict'
const test=require('node:test')
const assert=require('node:assert/strict')
global.self=global
global.FormDrivers={}
global.XLSX=require('../public/vendor/xlsx.full.min.js')
require('../public/excel-classify.js')
require('../public/fee-audit.js')
require('../public/forms-fees.js')
const str=v=>({v,t:'s'}),num=(v,f)=>({v,f,t:'n'})
const period='2031. 11. 01 ~ 2031. 11. 31'
const corrected=period.replace(/31$/,'30')
function sample(){
  const a={A3:str('2031년 11월'),S4:str('금월 부과액'),D7:str('장기수선충당금'),A23:str('합계'),
    A52:str(period),A66:str(corrected),B105:str('2029.01.01 ~ 2029.01.31'),G55:num(1),G56:num(1),G68:num(1),I35:num(1),
    S12:num(100),L59:num(100),S23:num(100,'SUM(S5:X22)'),X5:str('문자'),W5:{v:true,t:'b'},
    A79:str('갑'),A80:str('을'),A81:str('합계'),A113:str('합계')}
  const b={A1:str('11월분 관리비'),A3:str(period),C5:str('면적'),L6:str('장기수선충당금'),V6:str('부가세'),
    AA5:str('총납부금액'),A12:str('소계'),B8:str('갑'),B10:str('을'),X10:num(120),X12:num(120,'X10'),
    J10:num(40),M10:num(0),F31:num(3),Z8:num(0),Z10:num(160),Z12:num(160,'SUM(Z8,Z10)')}
  const display={A3:{...str(period),f:"'자료'!A3"},F20:{t:'e',v:23,f:'#REF!'}}
  const print={A70:str('갑'),A71:str('이전'),A72:str('을'),A85:str('이전'),'!rows':[]}
  print['!rows'][70]={hidden:true}
  for(const c of 'GMS'){
    print[c+70]=num(0,'자료!'+c+79)
    print[c+71]={t:'e',v:23,f:"'자료'!#REF!"}
    print[c+72]=num(0,'자료!'+c+80)
  }
  const book=(first,second)=>({SheetNames:['자료','출력'],Sheets:{자료:first,출력:second}})
  const t=book(a,print),d=book(b,display)
  function run(detail=false){
    const wb=detail?d:t
    return FormDrivers.fees({wb,kind:detail?'feeDetail':'feeTotal',ym:'2031-11',
      sources:detail?{feeTotal:[t]}:{feeDetail:[d]},value:(s,c)=>wb.Sheets[s][c]?.v,
      cell:(s,addr,type,suggest)=>({addr,suggest})})
  }
  return {a,b,t,d,run,print,display}
}
test('distinguishes stored amounts, ignores text and booleans in SUM, shows all peer errors and inactive dates',()=>{
  const {run,a}=sample()
  for(const detail of [false,true]){
    const r=run(detail)
    assert.deepEqual(r.stats.slice(0,3).map(s=>s[1]),['100','160','60'])
    assert.match(r.issues.join(' '),/명세서 원본.*F20/)
    assert.match(r.issues.join(' '),/G71, M71, S71/)
    assert.doesNotMatch(r.issues.join(' '),/전화/)
    assert.match(r.auditNotes.join(' '),/전화비.*유지/)
    assert.match(r.auditNotes.join(' '),/각각 일치/)
    assert.equal(r.repairPlan.total[0].raw,corrected)
    assert.deepEqual(r.repairPlan.detail.map(v=>[v.op,v.raw]),[['text',corrected],['cache',corrected]])
  }
  a.A107=num(1)
  assert.match(run().issues.join(' '),/전화/)
})
test('skips partial, inconsistent or malformed periods, changed totals and protected sources',()=>{
  for(const modify of [
    x=>x.b.A3=str(period.slice(0,-2)+'25'),x=>x.a.A52=str(period+'1'),
    x=>x.a.A52=str(period.slice(0,-2)+'32'),x=>x.b.A1=str('12월 관리비'),
    x=>x.a.A3=str('2030년 11월'),x=>x.a.S23.v=15,x=>x.a['!protect']={},
    x=>delete x.b.Z12
  ]){
    const source=sample()
    modify(source)
    assert.equal(source.run().repairPlan,undefined)
  }
})
test('only blank a confirmed orphan when hidden and unused by other formulas',()=>{
  const count=x=>x.run().repairPlan.total.filter(e=>e.op==='retire').length
  assert.equal(count(sample()),3)
  for(const alter of [x=>x.print['!rows'][70].hidden=false,x=>x.print.A71=str('갑'),
    x=>x.print.A72=str('병'),x=>x.a.A95=num(0,"SUM('출력'!G70:G72)"),
    x=>x.a.A95=num(0,"SUM('출력'!G:G)"),x=>x.a.A95=num(0,'INDIRECT(A3)')]){
    const x=sample()
    alter(x)
    assert.equal(count(x),0)
  }
})
test('verify rejects unplanned cell or layout changes',()=>{
  const {d,run}=sample(),next=structuredClone(d),edits=run().repairPlan.detail
  for(const e of edits)next.Sheets[e.sheet][e.addr].v=e.raw
  assert.ok(FeeAudit.verify(d,next,edits))
  next.Sheets.자료.X10.v++
  assert.ok(!FeeAudit.verify(d,next,edits))
  next.Sheets.자료.X10.v--
  next.Sheets.자료['!rows']=[{hidden:true}]
  assert.ok(!FeeAudit.verify(d,next,edits))
})
test('automatic preparation protects manual allocations, zeros and rates without a source',()=>{
  const {a,b,run}=sample()
  a.A52=b.A3=str(corrected)
  a.S22=num(123)
  const suggested=addr=>run(true).sections.flatMap(s=>s.rows.flat()).find(v=>v?.addr===addr)?.suggest
  for(const addr of ['X10','M10','J10','F31'])assert.equal(suggested(addr),undefined)
  delete b.X10
  assert.equal(suggested('X10'),100)
})
test('a matching full month folder and title take priority over a stale name',()=>{
  const {a,t}=sample()
  const period=()=>ExcelClassify.classify(t,'상가/2031.11/관리비총괄(2031.10).xlsx','2031-12').ym
  assert.equal(period(),'2031-11')
  a.A3=str('2031년 9월')
  assert.equal(period(),'2031-10')
})
test('Korean amount display handles zero thousands, ten-thousands, and millions',()=>{
  assert.equal(FeeAudit.words(100000001),'일억일')
  assert.equal(FeeAudit.words(12700500),'천이백칠십만오백')
  assert.equal(FeeAudit.words(-5),'')
})
test('replaces stale literal captions only when the sources agree and the text is not referenced',()=>{
  const {a,b,run}=sample()
  Object.assign(a,{D5:str('일반관리비'),I35:num(10),K31:num(50),S5:num(50),A68:str('총사용량'),G68:num(3),L68:num(90),AB68:num(30)})
  a.S23.v+=50
  Object.assign(b,{B17:str('평당단가'),I17:num(10),C12:num(10),D17:num(5),E17:str('(40/10.00)'),
    B37:str('총사용량'),F37:num(3),G37:num(90),T12:num(90),I37:str('(20/2㎥=10.00원)'),Q37:num(31)})
  const notes=()=>run().repairPlan.detail.filter(v=>v.addr!=='A3').map(v=>v.raw)
  assert.deepEqual(notes(),['(50/10.00)','(90/3㎥=30.00원)'])
  assert.match(run().auditNotes.join(' '),/Q37/)
  b.T12.v=89
  b.H20=num(0,'E17')
  assert.deepEqual(notes(),[])
})
