// Synthetic records only. Run with node --test tests/forms-pay.cjs.
'use strict'
const {test}=require('node:test')
const assert=require('node:assert/strict')
const fs=require('node:fs'),vm=require('node:vm')
const XLSX=require('../public/vendor/xlsx.full.min.js')
const self={FormDrivers:{}}
vm.runInNewContext(fs.readFileSync(require.resolve('../public/forms-pay.js'),'utf8'),{XLSX,self})
function wb(cells){
  const ws={'!ref':'A1:Z48'}
  for(const [key,v] of Object.entries(cells)){
    if(v!=null)ws[key]=typeof v==='object'?v:{v,t:typeof v==='number'?'n':'s'}
  }
  return {SheetNames:['명단'],Sheets:{명단:ws}}
}
const wage=(changes={})=>wb({
  H1:'2031년 12월분 급여대장',A6:'사원번호',B6:'성명',C6:'기본급',J6:'국민연금',K6:'건강보험',
  L6:'고용보험',M6:'장기요양보험',N6:'소득세',O6:'지방소득세',I8:'지급합계',O7:'공제합계',O8:'차인지급액',
  A9:'00721',B9:'연습사원',A10:'2030-08-01',C9:900,I11:900,O10:100,O11:800,K9:50,L9:20,N9:28,O9:2,
  A12:'합계',K12:50,L12:20,N12:28,O12:2,I14:900,O13:100,O14:800,...changes
})
const bank=(changes={})=>wb({
  A1:'2031년 12월 급여이체',A3:'사번',B3:'은행명',C3:'성 명',D3:'계좌 번호',E3:'지급액',
  A4:'00721',B4:'가상은행',C4:'연습사원',D4:'000-12345-98',...changes
})
function run(kind,target,sources={},edits={}){
  const value=(s,a)=>Object.hasOwn(edits,a)?edits[a]:target.Sheets[s][a]?.v
  const cell=(s,a,type,suggest)=>({addr:a,value:value(s,a),type,suggest,locked:!!target.Sheets[s][a]?.f})
  const m=self.FormDrivers[kind]({wb:target,sheet:'',ym:'2031-12',sources,value,cell,edits:Object.keys(edits)})
  m.field=a=>m.sections.flatMap(s=>s.rows.flat()).find(x=>x?.addr===a)
  m.table=title=>m.sections.find(s=>s.title===title)?.rows
  return m
}
test('세 줄 급여대장, 행 합계와 사번 대조, 개인식별정보 비표시',()=>{
  const b=self.readWageBook(wage())
  assert.equal(b.rows.length,1)
  assert.equal(b.ym,'2031-12')
  assert.equal(b.rows[0].join,'2030-08-01')
  assert.equal(b.total.tax,28)
  const m=run('transfer',bank(),{payroll:[wage()]})
  assert.equal(m.field('E4').suggest,800)
  assert.equal(m.field('D4'),undefined)
  assert.doesNotMatch(JSON.stringify(m),/연습사원|000-12345|00721|가상은행/)
  const changed=run('transfer',bank(),{payroll:[wage()]},{E4:799})
  assert.equal(changed.field('E4').suggest,undefined)
  assert.match(JSON.stringify(changed),/금액 다름/)
})
test('동명이인, 사번 충돌, 다른 월, 합계 오류, 근거 부족 시 이체액 자동 입력 보류',()=>{
  const conflict={C5:'연습사원',D5:'9999999',B5:'가상은행'}
  for(const [target,source] of [
    [bank({A4:null}),wage()],[bank({A4:'721'}),wage()],[bank({A4:null,...conflict}),wage()],
    [bank({A1:'급여이체'}),wage()],[bank(),wage({H1:'2031년 11월'})],[bank(),wage({O11:799})],
    [bank(),wage({O14:790})],[bank(),wage({K9:45})],
    [bank(),wage({I11:null})],[bank(),wage({O11:{t:'e',v:23,f:'#REF!'}})],
    [bank({B5:'가상은행',C5:'견본사원',D5:'0001234598'}),wage()]
  ])assert.equal(run('transfer',target,{payroll:[source]}).field('E4').suggest,undefined)
  assert.equal(run('transfer',bank(),{payroll:[wage(),wage()]}).field('E4').suggest,undefined)
})
test('지급과 공제 검산 및 합계 제안, 틀린 수식과 공란을 0으로 취급하지 않음',()=>{
  const m=run('payroll',wage({O14:700}))
  assert.equal(m.field('O14').suggest,800)
  assert.equal(m.table('급여 검산')[0][4],0)
  const missing=run('payroll',wage({I11:{t:'e',f:'#REF!',v:23},O11:null}))
  assert.equal(missing.stats.find(r=>r[0]==='지급 합계')[1],'—')
  assert.equal(missing.field('I14').suggest,undefined)
  assert.equal(missing.field('O11').suggest,undefined)
})
test('근태 월 필터와 한쪽 기록 누락, 입퇴사 및 본인부담액 차이 확인',()=>{
  const attendance=wb({E1:'사원번호',F1:'이름',G1:'근무일자',I1:'출근',J1:'퇴근',
    E3:'00721',F3:'연습사원',G3:'2031/12/01',I3:'09:00',
    E4:'00721',F4:'연습사원',G4:'2031/11/30',I4:'09:00'})
  const staff=wb({B3:'성명',E3:'입사일',F3:'퇴사일',B4:'연습사원',E4:'2030.08.01',F4:'2031.12.01'})
  const insurance=wb({A1:'2031년 12월',A2:'사번',B2:'건강보험료(본인부담)',A3:'00721',B3:49})
  const m=run('payroll',wage(),{attendance:[attendance],staff:[staff],insurance:[insurance]})
  assert.equal(m.table('근태 기록')[0][3],1)
  assert.equal(m.table('근태 기록')[0][4],1)
  assert.match(m.table('입퇴사 현황')[0][5],/당월 퇴사/)
  assert.equal(m.table('보험료 공제 비교')[0][6],'금액 다름')
  assert.equal(m.table('보험료 인원·합계')[0][5],1)
})
test('상가 작업완료 양식의 두 산식 분리, 수정 후 수식 캐시 제외',()=>{
  const t=wb({B11:'월 급여 내역',B13:'이름',M13:'국민연금',N13:'고용보험',P14:'공제계',Q14:'실수령액',
    T14:'공제계',U14:'실수령',Y14:'월 급여',B14:{f:'COUNTA(B15:B36)',v:1,t:'n'},
    B15:'연습사원',C15:'30.08.01',Q15:900,P16:100,Q16:{f:'Q15-P16',v:800,t:'n'},
    U15:920,T16:130,U16:790,Y15:900})
  const m=run('payroll',t,{payroll:[wage()]})
  assert.equal(m.table('상가 별도 산식')[0][3].value,790)
  assert.equal(m.table('급여대장 대조')[0][2],'성명·입사일 일치')
  const edited=run('payroll',t,{},{Y15:850})
  assert.equal(edited.stats.find(r=>r[0]==='실수령')[1],'—')
  assert.equal(edited.field('Q16'),undefined)
})
