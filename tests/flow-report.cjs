'use strict'
const {test}=require('node:test')
const assert=require('node:assert/strict')
const fs=require('node:fs'),path=require('node:path'),vm=require('node:vm')
const context=vm.createContext({FormDrivers:{},XLSX:require('../public/vendor/xlsx.full.min.js')})
context.self=context
for(const src of ['excel-match','forms-daily','flow-report'])
  vm.runInContext(fs.readFileSync(path.join(__dirname,'../public/'+src+'.js'),'utf8'),context)
const plan=x=>JSON.parse(JSON.stringify(context.FlowReport.plan(x)))
const day='2031-01-02',prev='2030-12-31',sheet='01.02'
const serial=d=>Date.parse(d)/86400000+25569
const formula=(f,v=0)=>({t:'n',v,f})
const toCell=v=>typeof v==='object'?v:{t:typeof v==='number'?'n':'s',v}
const report=(date=day,fields={})=>Object.fromEntries(Object.entries({
  '!ref':'A1:F42',B2:'총무과 일일 보고서',E5:serial(date),C18:'병원비 계좌수입',C19:'병원비 현금수입',C20:'카드수입',
  C21:'간병비',C22:'기타수입',D23:formula('SUM(D18:D22)'),D28:formula('SUM(D25:D27)'),E36:formula('SUM(E33:E35)'),
  ...fields
}).map(([k,v])=>[k,toCell(v)]))
const book=(s=report())=>({Sheets:{[sheet]:s},SheetNames:[sheet]})
const line=(id='G30',amount=64,category='소모품')=>({id,amount,category,payee:'테스트업체',memo:'테스트품목',note:'확인'})
const source=()=>({income:{bank:100,cash:20,card:30,care:40,other:50},expenses:[line(),line('G31',-3,'차감')]})
const write=(wb,job)=>{
  const target=job.copyTo||job.sheet
  if(job.copyTo){
    wb.Sheets[target]=structuredClone(wb.Sheets[job.sheet])
    wb.SheetNames.push(target)
    for(const a of job.clearOnCopy)delete wb.Sheets[target][a]
  }
  for(const {addr,raw} of job.edits){
    if(raw==='')delete wb.Sheets[target][addr]
    else wb.Sheets[target][addr]=toCell(raw)
  }
  for(const [addr,v] of Object.entries(job.formulaCache||{}))wb.Sheets[target][addr].v=v
  return wb.Sheets[target]
}
test('전용 칸이 없는 일일보고서의 간병비 처리 기준은 당일 계좌수입에만 적용된다',()=>{
  for(const [rule,separate,expected] of [['combined',false,140],['medical',false,100],['combined',true,100]]){
    const wb=book(report(day,separate?{}:{C21:'별도 항목'}))
    const data={...source(),careRule:rule,mixedCare:true,reportAmounts:{bank:100,care:40},holdTypes:['bank']}
    const result=plan({wb,day,source:data})
    assert.deepEqual(result.issues,[])
    const sheet=write(wb,result)
    assert.equal(sheet.D18.v,expected)
    assert.equal(sheet.D21?.v,separate?40:undefined)
    assert.equal(sheet.D23.v,expected+100+(separate?40:0))
    assert.equal(data.income.care,40)
  }
})
test('입력 후 동일 자료를 다시 받아도 중복하지 않고 날짜별 수입과 지출을 수정하고 삭제한다',()=>{
  const wb=book(),data=source(),before=structuredClone(wb)
  const first=plan({wb,day,source:data,sourceDay:day})
  assert.deepEqual(wb,before)
  assert.deepEqual(first.issues,[])
  assert.equal(first.matched,7)
  assert.equal(first.formulaCache.D23,240)
  assert.equal(first.formulaCache.D28,61)
  const s=write(wb,first)
  assert.equal(s.C25.v,'소모품')
  assert.equal(s.E25.v,'테스트업체 · 테스트품목 · 확인')
  assert.equal(s.D25.v,64)
  const unchanged=plan({wb,day,source:data,previous:first})
  assert.deepEqual(unchanged.edits,[])
  assert.deepEqual(unchanged.records,first.records)
  const next=plan({wb,day,source:{income:{cash:71,other:null},expenses:[line('G31',-9,'차감')]},previous:first})
  assert.equal(next.formulaCache.D23,241)
  assert.equal(next.formulaCache.D28,-9)
  write(wb,next)
  assert.equal(s.D19.v,71)
  assert.equal(s.D22,undefined)
  assert.equal(s.C25,undefined)
  assert.equal(s.D25,undefined)
  assert.equal(s.E25,undefined)
  assert.equal(s.D26.v,-9)
  assert.equal(Object.keys(next.records).length,5)
})
test('이전 보고서가 수기로 바뀌거나 수식이 생기면 쓰기를 중지한다',()=>{
  for(const [addr,value] of [['D25',111],['C25','다른 과목'],['E25','보고서 직접 입력'],['D18',formula('50+50',100)]]){
    const wb=book(),first=plan({wb,day,source:source()})
    const s=write(wb,first)
    s[addr]=toCell(value)
    const next=plan({wb,day,source:{income:{bank:125},expenses:[]},previous:first})
    assert.deepEqual(next.edits,[])
    assert.deepEqual(next.records,first.records)
    assert.match(next.issues.join(' '),/수기/)
  }
})
test('수기 금액과 채워진 칸을 보호하고 같은 내역을 중복 기입하지 않는다',()=>{
  const wb=book(report(day,{D18:350,D19:formula('10+10',20),C25:'소모품',D25:64,E26:'수기 메모'}))
  const m=plan({wb,day,source:source()})
  const s=write(wb,m)
  assert.equal(s.D18.v,350)
  assert.equal(s.D19.f,'10+10')
  assert.equal(s.D25.v,64)
  assert.equal(s.C26,undefined)
  assert.equal(s.E26.v,'수기 메모')
  assert.equal(s.D27.v,-3)
  assert.equal(m.records[day+':expense:G30'],undefined)
  assert.match(m.issues.join(' '),/기존 값/)
  assert.match(m.issues.join(' '),/수식/)
})
test('경리일보의 모호하거나 미완성인 항목과 이력을 유지한다',()=>{
  const wb=book(),first=plan({wb,day,source:source()})
  const s=write(wb,first)
  const next=plan({wb,day,source:{income:{bank:null,cash:55},holdTypes:['bank'],expenses:[],holdExpenses:true},previous:first})
  write(wb,next)
  assert.equal(s.D18.v,100)
  assert.equal(s.D19.v,55)
  assert.equal(s.D25.v,64)
  assert.deepEqual(first.records[day+':expense:G30'],next.records[day+':expense:G30'])
  const duplicate=plan({wb,day,source:{expenses:[line(),line()]},previous:next})
  assert.deepEqual(duplicate.edits,[])
  assert.deepEqual(duplicate.records,next.records)
  assert.match(duplicate.issues.join(' '),/중복/)
})
test('새 날짜 탭, 지난 연도 동명 탭 보존, 작성일·이월 초기화 및 합계',()=>{
  const wb=book(report('2030-01-02'))
  wb.Sheets['12.31']=report(prev,{D18:1200,C25:'전일',D25:formula('10+260',270),D26:800,E33:700})
  wb.SheetNames.push('12.31')
  const old=structuredClone(wb)
  const m=plan({wb,day,source:source()})
  assert.equal(m.sheet,'12.31')
  assert.equal(m.copyTo,'2031.01.02')
  assert.equal(m.formulaCache.E36,0)
  assert.equal(m.formulaCache.D28,61)
  const s=write(wb,m)
  assert.equal(s.E5.v,serial(day))
  assert.equal(s.D25.v,64)
  assert.equal(s.D25.f,undefined)
  assert.equal(s.E33,undefined)
  for(const n of old.SheetNames)assert.deepEqual(wb.Sheets[n],old.Sheets[n])
  const replay=plan({wb,day,previous:m,source:source()})
  assert.deepEqual(replay.edits,[])
  assert.equal(replay.copyTo,undefined)
  assert.deepEqual(replay.issues,[])
})
test('보고서의 수입 항목 누락·기존 금액 합산·행 부족 시 임의 추가 금지',()=>{
  const wb=book(report(day,{C21:'산재진료비',C22:'다른 항목',C25:'통합 수기',D25:61}))
  const m=plan({wb,day,source:source()})
  assert.equal(m.edits.length,3)
  assert.match(m.issues.join(' '),/간병비/)
  assert.match(m.issues.join(' '),/기타수입/)
  assert.match(m.issues.join(' '),/합산/)
  const full=book(report(day,{C25:'기존',C26:'내역',C27:'보존'}))
  const job=plan({wb:full,day,source:{expenses:[line()]}})
  assert.deepEqual(job.edits,[])
  assert.match(job.issues.join(' '),/빈 행/)
})
test('날짜 오류, 잠긴 시트, 잘못된 양식, 같은 날짜 중복 시트에 쓸 수 없다',()=>{
  const wb=book()
  const duplicate=book()
  duplicate.Sheets['복제']=report()
  duplicate.SheetNames.push('복제')
  for(const input of [{wb,sourceDay:prev},{wb:book(report(day,{'!protect':{}}))},{wb:book(report(day,{D23:130}))},{wb:duplicate}]){
    const job=plan({day,source:source(),...input})
    assert.deepEqual(job.edits,[])
    assert.ok(job.issues.length>0)
    assert.equal(job.copyTo,undefined)
  }
})
test('별도 수입은 양쪽의 정확한 항목명과 합계가 확인될 때만 이관한다',()=>{
  const wb=book(report(day,{C21:'의료급여 채권외',C22:'산재 진료비'}))
  const source={income:{other:30},receipts:[{type:'other',category:'산재진료비',amount:8},{type:'other',category:'산재 진료비',amount:22}]}
  const first=plan({wb,day,source})
  assert.equal(first.valid,true)
  assert.equal(first.edits.length,1)
  const s=write(wb,first)
  assert.equal(s.D22.v,30)
  const unclear=plan({wb,day,source:{income:{other:30},receipts:[{type:'other',category:'의료급여',amount:30}]},previous:first})
  assert.deepEqual(unclear.edits,[])
  assert.deepEqual(unclear.records,first.records)
  assert.match(unclear.issues.join(' '),/기타수입/)
  const next=plan({wb,day,source:{income:{other:null},receipts:[]},previous:first})
  write(wb,next)
  assert.equal(s.D22,undefined)
})
