// Synthetic workbooks only. Run with node --test tests/forms-tax.cjs.
'use strict'
const {test}=require('node:test')
const assert=require('node:assert/strict')
const fs=require('node:fs'),path=require('node:path'),vm=require('node:vm')
const XLSX=require('../public/vendor/xlsx.full.min.js')
const self={FormDrivers:{}}
for(const src of ['forms-pay.js','forms-tax.js']){
  vm.runInNewContext(fs.readFileSync(path.join(__dirname,'../public',src),'utf8'),{XLSX,self})
}
function wb(sheets){
  const Sheets={}
  for(const [sheet,cells] of Object.entries(sheets)){
    const ws=Sheets[sheet]={'!ref':'A1:O30'}
    for(const [key,v] of Object.entries(cells)){
      ws[key]=typeof v==='number'?{t:'n',v}:v.startsWith('=')?{t:'n',v:-999,f:v.slice(1)}:{t:'s',v}
    }
  }
  return {SheetNames:Object.keys(Sheets),Sheets}
}
function render(code,target,sources={},edits={},sheet=''){
  const value=(s,a)=>s===(sheet||'문서')&&Object.hasOwn(edits,a)?edits[a]:target.Sheets[s]?.[a]?.v
  const cell=(s,a,type,suggest)=>({sheet:s,addr:a,type,suggest,value:value(s,a)})
  const m=self.FormDrivers[code]({wb:target,sheet,ym:'2031-12',value,cell,sources})
  const fields=m.sections.flatMap(section=>section.rows).flat().filter(x=>x?.addr)
  m.field=a=>fields.find(f=>f.addr===a)
  return m
}
function cover(){
  const header={A2:'2032년 1월 8일 원천세 신고납부내역',A5:'◈ 12월 귀속 원천징수 내역',B7:'• 근로소득',
    C8:'인원수',D8:'총급여액',E8:'소득세',F8:'주민세',C9:1,D9:720,E9:234,F9:32,
    E10:-10,F10:-1,D11:'=SUM(D9:D10)',E11:'=SUM(E9:E10)',F11:'=SUM(F9:F10)',
    B14:'2032.1.8 납부할 총세액',E14:'소득세',F14:'주민세',
    E15:'=ROUNDDOWN((E11),-1)',F15:'=F11'}
  return wb({다른월:{...header,A5:'11월 귀속'},문서:header})
}
function wages(){
  return wb({급여:{H1:'2031년 12월분 급여대장',A6:'사원번호',B6:'성명',N6:'소득세',O6:'지방소득세',
    I8:'지급합계',O7:'공제합계',O8:'차인지급액',A9:'01',B9:'직원가',N9:262,O9:32,I11:900,
    A12:'합계',N12:262,O12:32,I14:900}})
}
test('귀속월은 1월 신고 시 전년 12월, 공제액은 대장과 대조하고 지급합계는 직접 확인',()=>{
  const m=render('tax',cover(),{payroll:[wages()]})
  assert.equal(m.sheet,'문서')
  assert.equal(m.field('E9').suggest,262)
  assert.equal(m.field('D9').suggest,undefined)
  assert.equal(m.field('F9').suggest,undefined)
  assert.equal(m.field('E11'),undefined)
  assert.equal(m.stats[1][1],'220')
  assert.equal(m.stats[2][1],'31')
  const edited=render('tax',cover(),{payroll:[wages()]},{E9:-34,F10:9})
  assert.equal(edited.stats[1][1],'-40')
  assert.equal(edited.stats[2][1],'41')
})
test('참고 자료의 중복·금액 불일치와 지원하지 않는 표지 수식은 자동 처리에서 제외',()=>{
  const m=render('tax',cover(),{payroll:[wages(),wages()]})
  assert.equal(m.field('E9').suggest,undefined)
  const t=cover(),p=wages()
  p.Sheets.급여.N12.v=0
  t.Sheets.문서.E15.f='INDIRECT("E11")'
  const check=render('tax',t,{payroll:[p]})
  assert.equal(check.field('E9').suggest,undefined)
  assert.equal(check.stats[1][1],'확인 필요')
  assert.ok(check.issues.some(z=>z.includes('E15')))
})
function confirm(){
  const cells={A1:'퇴직연금 부담금 내역',A2:'2031년 12월분',A4:'성명',B4:'전월 부담금',C4:'12월 부담금',
    A5:'직원가',B5:75,C5:130,D5:'=C5-B5',A6:'직원나',B6:50,C6:45,D6:'=C6-B6',
    A7:'총 계',B7:'=SUM(B5:B6)',C7:'=SUM(C5:C6)',D7:'=SUM(D5:D6)'}
  return wb({전월:{...cells,A2:'2031년 11월분',C4:'11월 부담금',C5:100,C6:50},문서:cells})
}
function bank(){
  return wb({validationData:{A1:'작성 예시'},명부:{
    B9:'ACCOUNT_PRIVATE',A12:'성명',B12:'주민번호',C12:'입금신청금액',
    C13:'기업부담금',D13:'개인부담금',E13:'계',A14:'직원가',B14:'ID_PRIVATE',C14:90,D14:7,
    E14:'=SUM(C14:D14)',A15:'다른직원',B15:'ID_PRIVATE',C15:10,E15:'=SUM(C15:D15)'
  }})
}
test('퇴직연금 전월 이월 비교와 편집 후 증감 계산, 은행 명단 누락 확인',()=>{
  const m=render('pension',confirm(),{pension:[bank()]},{C5:155})
  assert.equal(m.sheet,'문서')
  assert.equal(m.field('B5').suggest,100)
  assert.equal(m.field('C5').suggest,undefined)
  assert.equal(m.stats[2][1],200)
  assert.equal(m.stats[3][1],75)
  assert.ok(m.issues.some(s=>s.includes('상대 명단에만')))
})
test('은행 명부는 이름·주민번호·계좌번호를 내보내지 않고 일치한 기업부담금만 제안',()=>{
  const m=render('pension',bank(),{pension:[confirm()]})
  assert.equal(m.sheet,'명부')
  assert.equal(m.field('C14').suggest,130)
  assert.equal(m.field('D14').suggest,undefined)
  assert.equal(m.field('C15').suggest,undefined)
  assert.equal(m.stats[3][1],107)
  assert.doesNotMatch(JSON.stringify(m),/PRIVATE|직원가|다른직원/)
  const other=confirm()
  other.Sheets.문서.A6.v='직원가'
  const dup=render('pension',bank(),{pension:[other]})
  assert.equal(dup.field('C14').suggest,undefined)
  assert.ok(dup.issues.some(s=>s.includes('중복 성명')))
  const wrong=render('pension',bank(),{pension:[other]}, {},'validationData')
  assert.equal(wrong.sections.length,0)
})
