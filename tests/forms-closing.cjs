'use strict'
const {test}=require('node:test')
const assert=require('node:assert/strict')
const vm=require('node:vm')
const path=require('node:path')
const fs=require('node:fs')
const self={}
vm.runInNewContext(fs.readFileSync(path.join(__dirname,'../public/forms-closing.js'),'utf8'),{self})
const {plans,inspect}=self.ClosingChecks
const XLSX=require('../public/vendor/xlsx.full.min.js')
function book(sheets){
  const wb=XLSX.utils.book_new()
  for(const [name,rows] of Object.entries(sheets)){
    XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet(rows),name)
  }
  return wb
}
const scope={g:1,from:'2032-01',to:'2032-03',code:'vat'}
const metrics=out=>Object.fromEntries(out.stats)
const serial=(iso)=>Date.parse(iso)/86400000+25569
const headers=['구분','전표 일자','번호','거래처명','공급가액','세액','합계금액']
test('제출 구분과 사업장별 월별·기간별 추천자료',()=>{
  const item=(g,code,kind)=>plans(g,scope.from,scope.to,code).find(row=>row.kinds.includes(kind))
  assert.equal(item(2,'closing','ledger').monthly,true)
  assert.equal(item(3,'closing','ledger').monthly,false)
  assert.equal(item(1,'closing','bank').required,true)
  assert.equal(item(2,'closing','monthly').required,true)
  assert.ok(item(1,'vat','feeTotal'))
  assert.equal(item(3,'vat','feeTotal'),undefined)
  assert.equal(item(3,'vat','sales').required,true)
  assert.equal(item(2,'withholding','carePay').required,true)
  assert.equal(item(1,'withholding','carePay'),undefined)
  assert.equal(item(1,'withholding','tax').monthly,true)
  assert.equal(item(3,'withholding','payroll').required,false)
})
test('매입매출장 일반·취소·윤일·소계 행을 구분하고 원본 및 거래처를 보호한다',()=>{
  const wb=book({'표':[['상가 매입매출장 2032년'],headers,
    ['매출',serial('2032-01-08'),1,'PRIVATE','1,000',100,1100],
    ['매출','2032-01-08',2,'PRIVATE','(200)',-20,-220],
    ['매입','20320229',1,'PRIVATE',400,0,400],
    ['','월계','','',700,10,710]
  ]})
  const before=JSON.stringify(wb)
  const out=inspect(wb,'sales',scope),stats=metrics(out)
  assert.equal(stats['기간 내 전표'],3)
  assert.equal(stats['매입 공급가액'],400)
  assert.equal(stats['매출 세액'],80)
  assert.equal(stats['매출 합계'],880)
  assert.equal(out.issues.length,0)
  assert.match(out.notes.join(' '),/2032-03/)
  assert.doesNotMatch(JSON.stringify(out),/PRIVATE/)
  assert.equal(before,JSON.stringify(wb))
})
test('매입매출장 전표별 합계·중복·날짜·누락·사업장 및 기간 외 거래를 확인한다',()=>{
  const entry=['매입','2032-03-02',7,'PRIVATE',100,10,120]
  const wb=book({'목록':[['아키디컬 결산'],headers,entry,entry,
    ['매입','2032-02-30',8,'PRIVATE',100,10,110],
    ['미분류','2032-03-02',9,'',100,undefined,100],
    ['매출','2032-04-09',10,'PRIVATE',100,10,110]
  ]})
  const out=inspect(wb,'sales',scope)
  assert.equal(metrics(out)['기간 내 전표'],3)
  assert.equal(metrics(out)['합계 차이'],2)
  const errors=out.issues.join(' ')
  for(const word of ['전표일자','동일 전표','기간 밖','거래처','구분','사업장','합계가 다른'])assert.ok(errors.includes(word),errors)
  assert.doesNotMatch(JSON.stringify(out),/PRIVATE/)
})
function summary(prev,inc,exp,now){
  return [['구분',,,'전일잔액','수 입','지 출','금일잔액'],['비공개계좌',,,prev,inc,exp,now]]
}
test('병원 경리일보의 일자별 금액과 동일 계정 이월을 대조한다',()=>{
  const wb=book({'1.3':[['병원 경리일보'],[],[,,,serial('2032-01-03')],...summary(100,30,20,110)],
    '1.4':[[],[],[,,,serial('2032-01-04')],...summary(111,0,10,99)]})
  const out=inspect(wb,'ledger',{...scope,g:2,code:'closing'})
  assert.equal(metrics(out)['기간 내 경리일보'],2)
  assert.equal(metrics(out)['잔액 차이'],1)
  assert.equal(metrics(out)['이월 확인'],1)
  assert.match(out.issues.join(' '),/G5/)
  assert.doesNotMatch(JSON.stringify(out),/비공개계좌|월 시트가 없습니다/)
})
test('연간 장부 시트의 표제·거래일 불일치와 누락 월 표시',()=>{
  const wb=book({'2032.02':[['상가 경리일보'],[],[],[],['2032년 1월'],...summary(20,5,null,25),
    ['구분',,'날짜',,,,'금액'],[,,serial('2032-01-22'),,,,12],[,,serial('2032-01-30'),,,,0]],
    '2031.12':summary(11,3,5,9)})
  const out=inspect(wb,'ledger',{...scope,code:'closing'})
  assert.equal(metrics(out)['잔액 검산'],1)
  assert.equal(metrics(out)['잔액 차이'],0)
  const issues=out.issues.join(' ')
  assert.match(issues,/2032-01, 2032-03/)
  assert.match(issues,/월이 다른 행 1건/)
  assert.match(issues,/표제와 시트/)
  assert.match(issues,/기간 밖/)
})
test('기타 자료의 계산 오류와 범위·개인정보 안내 및 잘못된 서식 표시',()=>{
  const wb=book({'2031.12':[['급여대장'],[12]]})
  wb.Sheets['2031.12'].A2.f='#REF!+1'
  const out=inspect(wb,'payroll',{...scope,code:'withholding'})
  assert.equal(metrics(out)['수식·계산 오류'],1)
  assert.match(out.issues.join(' '),/선택한 기간/)
  assert.match(out.notes.join(' '),/개인정보/)
  for(const kind of ['ledger','sales'])assert.match(inspect(wb,kind,scope).issues.join(' '),/찾지 못했습니다/)
})
