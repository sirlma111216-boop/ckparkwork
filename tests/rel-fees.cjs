'use strict'
const test=require('node:test')
const assert=require('node:assert/strict')
global.self=global
global.XLSX=require('../public/vendor/xlsx.full.min.js')
for(const f of ['sheet-calc','rel-index','rel-core','rel-fees'])require('../public/'+f+'.js')
const month='2026-04'
function book(k,cells,ym=month){
  const ws={'!ref':'A1:AB120'}
  for(const [addr,v] of Object.entries(cells))ws[addr]=typeof v==='object'?v:{t:typeof v==='number'?'n':'s',v}
  return {k,g:1,ym,id:k+ym,name:k+'.xlsx',path:'관리비/'+ym+'/'+k+'.xlsx',wb:{SheetNames:['자료'],Sheets:{자료:ws}}}
}
function total(ym=month){
  return book('feeTotal',{
    A3:ym.replace('-','년')+'월',M4:'전월 부과액',S4:'금월부과액',D5:'일반관리비',M5:300,S5:350,
    D7:'청소비',M7:100,S7:120,A23:'합계',A34:'일반관리비 단가',I35:60,
    A52:ym+'.01~'+ym+(ym.endsWith('05')?'.31':'.30'),A55:'점포(전용)전기사용량',G55:120,L55:540,
    A56:'공용전기 사용량',G56:10,A58:'전력기금',M62:{f:'L55/G55',t:'n',v:40},A63:'공용전기단가',
    A69:'점포(전용)수도사용량',A70:'공용 수도 사용량'
  },ym)
}
function detail(){
  return book('feeDetail',{
    A1:'4월 점포별 내역',A3:'2026년 4월 1일 ~ 2026년 4월 30일',A5:'호수',C5:'면적',D5:'전기 사용량',E5:'수도 사용량',
    C8:30,B8:'상가',A12:'소계',B25:'점포전용 전기사용량',G25:100,B26:'공용전기사용량',G26:10,
    B28:'점포 전용전기사용량 단가',F29:5.4,B38:'전용수도사용량',B39:'공용수도사용량'
  })
}
function plan(s,t,addr,before){
  const changes=[{addr,sheet:'자료',before,raw:s.wb.Sheets.자료[addr].v}]
  const ym=RelFees.period({source:s,changes,ym:s.ym})
  const original=JSON.stringify([s,t])
  const p=RelFees.plan({source:s,target:t,ym,changes})
  assert.equal(JSON.stringify([s,t]),original)
  return p
}
test('meter input recalculates the linked rate without stale caches or repeated copies',()=>{
  const s=total(),t=detail()
  const p=plan(s,t,'G55',100)
  assert.deepEqual(p.edits.map(x=>[x.addr,x.expected,x.raw]),[['G25',100,120],['F29',5.4,4.5]])
  assert.equal(RelCore.protect(t,p,s.id).edits.length,2)
  t.wb.Sheets.자료.G25.v=120
  t.wb.Sheets.자료.F29.v=4.5
  assert.equal(plan(s,t,'G55',100).edits.length,0)
  t.wb.Sheets.자료.G25.v=101
  const guarded=RelCore.protect(t,plan(s,t,'G55',100),s.id)
  assert.ok(guarded.conflict)
  assert.deepEqual(guarded.edits,[])
})
test('direct inputs support corrections from either side, prices are not inverted',()=>{
  const d=detail(),t=total()
  assert.deepEqual(plan(d,t,'G25',120).edits.map(x=>[x.addr,x.raw]),[['G55',100]])
  assert.deepEqual(plan(d,t,'F29',4.5).edits,[])
  t.wb.Sheets.자료.G55.f='SUM(G1:G3)'
  assert.deepEqual(plan(d,t,'G25',120).edits,[])
})
test('same month only, excluding partial periods and output copies',()=>{
  for(const edit of [
    t=>{t.wb.Sheets.자료.A3.v='2026.4.1 ~ 2026.4.20'},
    t=>{t.wb.Sheets.자료.A3.v='2026.4.1 ~ 2026.4.31'},
    t=>{t.wb.Sheets.자료.A3.f='A1'},
    t=>{t.path='기타/대상.xlsx'},
    t=>{t.g=2},
    t=>{t.wb.Sheets.자료['!protect']={}},
    t=>{t.wb.SheetNames.push('두번째');t.wb.Sheets.두번째=t.wb.Sheets.자료}
  ]){
    const t=detail()
    edit(t)
    assert.deepEqual(plan(total(),t,'G55',100).edits,[])
  }
  const t=detail()
  t.wb.Sheets.자료.G25.f='SUM(A15:A18)'
  t.wb.Sheets.자료.F29.F='F29:F30'
  assert.deepEqual(plan(total(),t,'G55',100).edits,[])
})
test('next month opening values must match the exact charge caption',()=>{
  const s=total(),t=total('2026-05')
  t.wb.Sheets.자료.M5.v=320
  const p=plan(s,t,'S5',320)
  assert.deepEqual(p.edits.map(x=>[x.addr,x.expected,x.raw]),[['M5',320,350]])
  t.wb.Sheets.자료.D7.v='일반관리비'
  assert.deepEqual(plan(s,t,'S5',320).edits,[])
})
test('older horizontal prices follow paired headers, not a guessed column',()=>{
  const t=detail(),s=total(),ws=t.wb.Sheets.자료
  delete ws.B25
  ws.F18={t:'s',v:'일반관리비 단가'}
  ws.T17={t:'s',v:'전기요금'}
  ws.T18={t:'s',v:'전용 단가'}
  ws.T19={t:'n',v:5.4}
  assert.deepEqual(plan(s,t,'G55',100).edits.map(x=>x.addr),['T19'])
  ws.T19.v=4.1
  assert.deepEqual(plan(s,t,'G55',100).edits,[])
})
test('multi-month meter uses actual edited tab and reconciles the established reading',()=>{
  const s=book('other',{A1:'2026년 4월 전기사용량',B3:'당월검침',C3:'전월검침',H3:'사용량',
    A18:'상가합계',A19:'공용',A20:'일반',A21:'정화조',H20:150},'2000-01')
  s.path='관리비/2026-04/전기사용량.xlsx'
  const t=total()
  assert.deepEqual(plan(s,t,'H20',120).edits.map(x=>[x.addr,x.raw]),[['G55',150]])
  assert.deepEqual(plan(s,t,'H20',119).edits,[])
})
