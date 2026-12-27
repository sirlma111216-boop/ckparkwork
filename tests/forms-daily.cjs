'use strict'
// Real form driver + real local reconciliation parser. No files leave this test.
const {test}=require('node:test')
const assert=require('node:assert/strict')
const vm=require('node:vm')
const path=require('node:path')
const fs=require('node:fs')
const XLSX=require('../public/vendor/xlsx.full.min.js')
const context=vm.createContext({FormDrivers:{},XLSX})
context.self=context
for(const src of ['excel-match','forms-daily']){
  vm.runInContext(fs.readFileSync(path.join(__dirname,'../public/'+src+'.js'),'utf8'),context)
}
const book=Sheets=>({Sheets,SheetNames:Object.keys(Sheets)})
const formula=(f,v=0)=>({t:'n',f,v})
const sheet=values=>{
  const s={'!ref':'A1:W60'}
  for(const [a,v] of Object.entries(values)){
    s[a]=typeof v==='object'?v:{t:typeof v==='number'?'n':'s',v}
  }
  return s
}
const serial=d=>Date.parse(d)/86400000+25569
const day='2032-02-29', prior='2032-02-28'
function preview(code,wb,{sources={},changes={},selected='',date=day}={}){
  const value=(sheet,addr)=>changes[addr]??wb.Sheets[sheet]?.[addr]?.v
  const cell=(sheet,addr,type='text',suggest,reason,copyNumber=false)=>({sheet,addr,type,suggest,reason,value:value(sheet,addr),locked:!!wb.Sheets[sheet]?.[addr]?.f&&!copyNumber})
  const edits=Object.entries(changes).map(([addr,raw])=>({addr,raw}))
  const out=context.FormDrivers[code]({code,wb,sources,sheet:selected,day:date,ym:date.slice(0,7),value,cell,edits})
  const cells=out.sections.flatMap(s=>s.rows.flat().filter(t=>t?.addr))
  const get=a=>cells.find(c=>c.addr===a)
  const apply=()=>Object.fromEntries(cells.filter(c=>!c.locked&&c.suggest!==undefined).map(c=>[c.addr,c.suggest]))
  return {out,stats:Object.fromEntries(out.stats),issues:out.issues.join(' '),get,apply}
}
const hospital=(date,overrides={})=>sheet({
  D3:serial(date),E4:'수 입',A5:'현금',D5:100,E5:5,F5:2,G5:formula('D5+E5-F5',103),
  A6:'하나은행(수입)',D6:200,E6:20,F6:10,G6:formula('D6+E6-F6',210),
  A20:'하나은행',B20:'외래정산',A21:'하나은행',B21:'간병비',
  B22:'병원비현금수입',B23:'간병비현금수입',B24:'카드수입',
  G25:formula('SUM($G$20:$G$24)'),G28:formula('SUM(G26:G27)'),
  A29:'지출 내역',G33:formula('SUM(G30:G32)'),G36:formula('SUM(G34:G35)'),
  ...overrides
})
function sources(){
  const receipts=XLSX.utils.aoa_to_sheet([
    ['입금일','입금자','환자명','구분','외래정산','중간정산','중도금','퇴원정산','병원비총계','간병비','합계'],
    [serial(day),'비공개입금','비공개환자','일반',120,0,0,0,120,30,150],
    [day,'비공개입금','비공개환자','정정',-20,0,0,0,-20,0,-20],
    [prior,'과거','과거','일반',900,0,0,0,900,0,900],
    [day,'금액오류','오류','일반','확인필요',0,0,0,30,0,30]
  ])
  const cash=(x)=>XLSX.utils.aoa_to_sheet([
    ['수납일','양방현금','한방현금','진료비합계','간병비현금'],[day,x,0,x,10]
  ])
  const bank=XLSX.utils.aoa_to_sheet([['입금일','입금자','입금액'],[day,'비공개입금',131]])
  return {
    receipt:[book({'하나은행':receipts,'현금':cash(50)})],
    cash:[book({'현금':cash(40)})],bank:[book({'하나':bank})],
    monthly:[book({'월 지출':sheet({B4:'지출일',E4:'금액',B5:serial(day),C5:'가상상점',D5:'문구',E5:8,F5:'소모품',B6:prior,E6:98})})]
  }
}
test('경리일보 복제 제안은 전일 이월·당일 전표만 사용하며 입금표와 계좌·현금을 중복 합산하지 않는다',()=>{
  const wb=book({'02.28':hospital(prior,{G24:50,G31:10})})
  const before=JSON.stringify(wb),refs=sources()
  const {out,get,issues,apply}=preview('ledger',wb,{sources:refs})
  assert.equal(out.copyTo,'02.29')
  assert.equal(get('D3').suggest,day)
  assert.equal(get('D5').suggest,103)
  assert.equal(get('D6').suggest,210)
  assert.equal(get('E5').suggest,50)
  assert.equal(get('E6').suggest,130)
  assert.deepEqual(['G20','G21','G22','G23'].map(a=>get(a).suggest),[100,30,40,10])
  assert.equal(get('G24').suggest,'')
  assert.equal(get('G30').suggest,8)
  assert.equal(get('B30').suggest,'소모품')
  assert.equal(get('G31').suggest,'')
  assert.match(issues,/계좌 장부 간/)
  assert.match(issues,/현금 장부 간/)
  assert.match(issues,/1행을 합산에서 제외/)
  assert.doesNotMatch(JSON.stringify(out),/비공개환자|비공개입금/)
  const applied=preview('ledger',wb,{sources:refs,changes:{...apply(),F6:8}})
  assert.equal(applied.stats['수입'],180)
  assert.equal(applied.stats['금일잔액'],485)
  assert.doesNotMatch(applied.issues,/상단 수입|상단 지출/)
  assert.equal(JSON.stringify(wb),before)
})
test('같은 날짜 시트 중복 생성, 기존 지출 중복 입력 및 불완전한 서식 복제를 막는다',()=>{
  const wb=book({'02.28':hospital(prior), '02.29':hospital(day,{G30:8})})
  const same=preview('ledger',wb,{sources:sources()})
  assert.equal(same.out.sheet,'02.29')
  assert.equal(same.out.copyTo,undefined)
  assert.equal(same.get('G31').suggest,undefined)
  assert.match(same.issues,/기존 지출/)
  const wrong=preview('ledger',wb,{selected:'02.28'})
  assert.equal(wrong.out.sections.length,0)
  assert.match(wrong.issues,/이미 있습니다/)
  for(const [code,fields] of [['ledger',{D3:serial(prior),E4:'수입'}],['report',{E5:serial(prior),B2:'일일보고'}]]){
    const bad=preview(code,book({'02.28':sheet(fields)}))
    assert.equal(bad.out.copyTo,undefined)
    assert.match(bad.issues,/범위를 찾지 못|합계 수식 위치/)
    assert.equal(bad.out.sections.length,0)
    assert.deepEqual(bad.apply(),{})
    assert.doesNotMatch(bad.out.notes.join(' '),/복제/)
  }
})
test('복제 시 원래 값은 한 번만 비우고 수동 재입력과 자동 제안은 유지한다',()=>{
  const wb=book({'02.28':hospital(prior,{G24:45,G31:9})}),refs=sources()
  const initial=preview('ledger',wb,{sources:refs})
  assert.equal(initial.get('G24').suggest,'')
  assert.equal(initial.get('G31').suggest,'')
  const next=preview('ledger',wb,{sources:refs,changes:{D3:serial(day),G24:52,G31:9}})
  assert.equal(next.get('G24').suggest,undefined)
  assert.equal(next.get('G31').suggest,undefined)
  assert.equal(next.get('G30').suggest,8)
  assert.equal(next.get('E6').suggest,130)
  assert.equal(next.out.copyTo,'02.29')
})
test('간단한 은행 원장은 세부 명세를 임의 분류하지 않고 수식 및 계좌이동 불일치를 알린다',()=>{
  const wb=book({'02.28':hospital(prior,{G5:formula('D5+E5-F5',0),G26:11,G30:formula('5+6',11)})})
  const {issues,get}=preview('ledger',wb,{sources:{bank:sources().bank}})
  assert.equal(get('E6').suggest,131)
  assert.equal(get('G20').suggest,undefined)
  assert.equal(get('G30').locked,false)
  assert.equal(get('G30').suggest,'')
  assert.match(issues,/계좌 세부 내역/)
  assert.match(issues,/이체 입금과 출금/)
  assert.match(issues,/전일 G5/)
  assert.match(issues,/잠긴 수식/)
})
const report=(date,overrides={})=>sheet({
  B2:'총무과 일일 보고서',E5:serial(date),
  B8:'당일휴가',B10:'익일휴가',C10:'총무',D10:'휴가자',B12:'구분',B13:'입사자',B14:'퇴사자',
  '!merges':[{s:{c:1,r:7},e:{c:1,r:8}},{s:{c:1,r:9},e:{c:1,r:10}}],
  C18:'병원비계좌수입',C19:'병원비현금수입',C20:'카드수입',D21:formula('SUM(D18:D20)'),
  D27:formula('SUM(D24:D26)'),E34:formula('SUM(E31:E33)'),...overrides
})
test('총무 일일보고는 간병비 제외, 경리일보 카드 수입과 법인카드 지출 분리, 휴가 및 입퇴사 연동',()=>{
  const refs=sources()
  refs.ledger=[book({'02.29':hospital(day,{G24:70,G30:8,B30:'소모품',E30:'문구'})})]
  refs.card=[book({'카드':sheet({E1:'이용일자',F1:'이용금액',H1:'사용내역',E2:day,F2:60,H2:'소모품',E3:day,F3:-12,E4:prior,F4:120})})]
  refs.staff=[book({
    '입사자(전체)':sheet({B3:'성명',C3:'부서',B4:'신규직원',C4:'총무',E4:day}),
    '퇴사자(전체)':sheet({B3:'성명',C3:'부서',B4:'퇴사직원',C4:'총무',F4:day})
  })]
  const wb=book({'02.28':report(prior)})
  const {out,get,apply}=preview('report',wb,{sources:refs})
  assert.equal(out.copyTo,'02.29')
  assert.equal(get('D8').suggest,'휴가자')
  assert.equal(get('D10').suggest,'')
  assert.equal(get('D13').suggest,'신규직원')
  assert.equal(get('D14').suggest,'퇴사직원')
  assert.equal(get('D18').suggest,100)
  assert.equal(get('D19').suggest,40)
  assert.equal(get('D20').suggest,70)
  assert.equal(get('D24').suggest,8)
  assert.equal(get('E31').suggest,60)
  assert.equal(get('E32').suggest,-12)
  const {stats}=preview('report',wb,{sources:refs,changes:apply()})
  assert.deepEqual(stats,{'수입':210,'지출':8,'법인카드':48,'입퇴사':2})
})
test('총무 보고의 동일일 경리일보 대체 집계와 기입된 수입 차이 표시',()=>{
  const refs={ledger:[book({'02.29':hospital(day,{G20:123,G22:23})})]}
  const wb=book({'02.29':report(day,{D18:111})})
  const {get,issues,out}=preview('report',wb,{sources:refs})
  assert.equal(out.copyTo,undefined)
  assert.equal(get('D18').suggest,123)
  assert.equal(get('D19').suggest,23)
  assert.match(issues,/D18의 원본 수입/)
  assert.equal(get('D8').suggest,undefined)
})
const annual=overrides=>sheet({
  A5:'기간 2032년 01월 01일 ~ 2032년 01월 31일',G6:'전일잔액',K6:'수입',O6:'지출',
  A7:'현금',A8:'하나은행',A9:'총계',G7:10,K7:5,O7:3,G8:30,K8:4,O8:1,
  A20:'현금',C20:day,S20:28,C21:prior,S21:2,A22:'하나',C22:'2032-01-12',S22:98,
  S23:formula('SUM(S20:S22)'),A30:'하나',C30:serial(day),S30:4,S32:formula('SUM(S30:S31)'),
  ...overrides
})
test('월별 경리일보는 윤년 말일·전월 이월과 수정 금액 반영, 다른 달 항목 제외',()=>{
  const wb=book({'2032.01':annual(), '2032.02':annual()})
  const {get,issues,out}=preview('ledger',wb,{changes:{S20:38}})
  assert.equal(out.sheet,'2032.02')
  assert.match(get('A5').suggest,/2032년 02월 29일$/)
  assert.equal(get('G7').suggest,12)
  assert.equal(get('G8').suggest,33)
  assert.equal(get('K7').suggest,40)
  assert.equal(get('O8').suggest,4)
  assert.equal(get('K8').suggest,0)
  assert.match(issues,/C22/)
  assert.match(issues,/계정 합계/)
})
test('월별 계정을 바꾸면 하위 빈 계정도 변경을 따르고 이전 합계는 0으로 조정한다',()=>{
  const wb=book({'2032.02':annual()})
  const moved=preview('ledger',wb,{changes:{A20:'하나은행'}})
  assert.equal(moved.get('K7').suggest,0)
  assert.equal(moved.get('K8').suggest,30)
  const split=preview('ledger',wb,{changes:{A21:'하나은행'}})
  assert.equal(split.get('K7').suggest,28)
  assert.equal(split.get('K8').suggest,2)
  const redated=preview('ledger',wb,{changes:{C30:serial('2032-03-01')}})
  assert.equal(redated.get('O8').suggest,0)
})
test('같은 월일의 다음 해 일보는 직전일을 복제하고 연도가 포함된 탭으로 구분한다',()=>{
  for(const [code,make] of [['ledger',hospital],['report',report]]){
    const files={'01.02':make('2031-01-02'),'12.31':make('2031-12-31')}
    const date='2032-01-02'
    const next=preview(code,book(files),{date})
    assert.equal(next.out.sheet,'12.31')
    assert.equal(next.out.copyTo,'2032.01.02')
    const existing=preview(code,book({...files,'2032.01.02':make(date)}),{date})
    assert.equal(existing.out.copyTo,undefined)
    assert.equal(existing.out.sheet,'2032.01.02')
    const mismatch=preview(code,book({...files,'2032.01.02':make('2030-12-31')}),{date})
    assert.equal(mismatch.out.sections.length,0)
    assert.deepEqual(mismatch.apply(),{})
  }
})
test('복제할 시트의 상수식 거래만 초기화하고, 원래 시트와 참조 수식은 잠긴 상태로 유지한다',()=>{
  const source=hospital(prior,{I5:formula('120-10',110),G30:formula('30+45',75),G31:formula('G30',75),G32:50,B20:'이전이름 외래정산'})
  const wb=book({'02.28':source})
  const current=preview('ledger',wb,{date:prior})
  assert.equal(current.out.clearOnCopy,undefined)
  assert.equal(current.get('G30').locked,true)
  const next=preview('ledger',wb)
  assert.equal(next.get('G30').locked,false)
  assert.equal(next.get('G31').locked,true)
  assert.equal(next.get('B20').copyDefault,'외래정산')
  assert.ok(next.out.clearOnCopy.includes('G30'))
  assert.ok(next.out.clearOnCopy.includes('G32'))
  assert.ok(!next.out.clearOnCopy.some(a=>['I5','G31','D3'].includes(a)))
  assert.equal(next.out.formulaCache.G33,0)
  const input=preview('ledger',wb,{changes:{G30:75,G32:15}})
  assert.equal(input.out.formulaCache.G31,75)
  assert.equal(input.out.formulaCache.G33,165)
  assert.equal(source.G30.f,'30+45')
})
test('경리일보 및 보고서 수식 저장값은 입력을 반영하고 외부 참조와 순환·미지원 수식은 제외한다',()=>{
  const s=hospital(day,{
    G16:formula('G5+G6',0),G24:500,G30:45,G31:55,
    J11:formula("'외부'!K3",0),J12:formula('J11+2',1),J13:formula('SUM(J11:J12)',1),
    J14:formula('J15'),J15:formula('J14'),J16:formula('SOMEFUNC(1)'),J17:formula('SUM(G30:G31)',0)
  })
  const m=preview('ledger',book({'02.29':s}),{changes:{F5:40,E6:25,G30:60}}).out
  assert.equal(m.formulaCache.G5,65)
  assert.equal(m.formulaCache.G6,215)
  assert.equal(m.formulaCache.G16,280)
  assert.equal(m.formulaCache.G25,500)
  assert.equal(m.formulaCache.G33,115)
  assert.equal(m.formulaCache.J17,115)
  for(let r=11;r<=16;r++)assert.equal(m.formulaCache['J'+r],undefined)
  const r=preview('report',book({'02.29':report(day)}),{changes:{D18:20,D19:40,D20:50,D24:20,E31:120,E32:-20}}).out
  assert.equal(r.formulaCache.D21,110)
  assert.equal(r.formulaCache.D27,20)
  assert.equal(r.formulaCache.E34,100)
})
test('월별 장부의 병합 열 합산 및 입력 후 날짜 제안을 다시 계산한다',()=>{
  const wb=book({'2032.01':annual({S23:formula('SUM(S20:V22)'),S7:formula('G7+K7-O7')})})
  const m=preview('ledger',wb,{changes:{G7:12,K7:40,O7:3,S20:40,C20:'',S21:10,C21:serial(day)}})
  assert.equal(m.out.copyTo,'2032.02')
  assert.equal(m.get('C20').suggest,day)
  assert.equal(m.get('C21').suggest,undefined)
  assert.equal(m.out.formulaCache.S23,50)
  assert.equal(m.out.formulaCache.S7,49)
})

const simulationDay='2026-12-29'
function simulatedJournal(date,overrides={}){
  return {...sheet({
    D3:serial(date),E4:'수 입',F4:'지 출',
    A7:'기업5(지출)',D7:50000,G7:formula('D7+E7-F7'),
    A12:'국민1(수입)',D12:200000,G12:formula('D12+E12-F12'),
    A15:'예금계',E15:formula('SUM(E6:E14)'),F15:formula('SUM(F6:F14)'),
    A18:'수입내역',G116:formula('SUM(G20:G115)'),G141:formula('SUM(G117:G140)'),
    A144:'지출내역',G191:formula('SUM(G146:G190)'),G214:formula('SUM(G192:G213)'),
    ...overrides
  }),'!ref':'A1:J215'}
}
async function simulateInputs(ws,input,group=2){
  const tab=ws.D3.v===serial(simulationDay)?'12.29':'12.28'
  return simulateLedger(book({[tab]:ws}),tab,input,group,simulationDay)
}
async function simulateLedger(wb,tab,input,group,date,cleanMonth=false){
  let reply
  const ctx=vm.createContext({XLSX,TextDecoder,TextEncoder,Blob,DecompressionStream,Response,URL,postMessage:r=>{reply=r}})
  ctx.self=ctx
  ctx.importScripts=(...scripts)=>{
    for(const f of scripts)if(!f.startsWith('vendor/'))vm.runInContext(fs.readFileSync(path.join(__dirname,'../public',f),'utf8'),ctx)
  }
  ctx.importScripts('forms-worker.js','forms-grid.js')
  const grid=vm.runInContext('Object.create(FormGrid.prototype)',ctx)
  const file=new Blob([XLSX.write(wb,{type:'buffer',bookType:'xlsx'})])
  const initial={file,g:group,day:date,code:'ledger',kind:'ledger',refs:[]}
  Object.assign(grid,{input:{...initial,linkId:'test'},sheet:tab,cleanMonth,edits:new Map(),request:async job=>{
    await ctx.onmessage({data:{...job,sheet:tab,manual:[],cleanMonth,edits:[...grid.edits.values()]}})
    assert.ok(reply.model,reply.error)
    return reply.model
  }})
  grid.model=await grid.request(initial)
  await grid.prepareCopy()
  for(const [addr,raw] of Object.entries(input)){
    const c=grid.cells.get(grid.key({sheet:tab,addr}))
    assert.ok(c,addr)
    grid.set(c,raw,'직접 입력')
  }
  const model=await grid.request()
  const patch=Object.fromEntries(grid.changes(model,[...grid.edits.values()]).edits.map(x=>[x.addr,x.raw]))
  return {model,patch,derived:Object.fromEntries((model.derivedEdits||[]).map(x=>[x.addr,x.raw]))}
}
test('12월 29일의 수입 두 건과 지출 한 건이 자금 현황, 잔액 및 내보내기에 반영된다',async()=>{
  const ws=simulatedJournal('2026-12-28',{A42:'국민1',G42:1000,E12:1000,A146:'기업5',G146:500,F7:500})
  const {model,patch,derived}=await simulateInputs(ws,{
    A42:'국민1',B42:'가상 중간정산',G42:345600,A43:'국민1',B43:'가상 간병비',G43:120000,
    A146:'기업5',B146:'소모품',G146:23500
  })
  assert.equal(model.copyTo,'12.29')
  assert.deepEqual(derived,{E12:465600,F7:23500})
  assert.equal(patch.E12,465600)
  assert.equal(patch.F7,23500)
  assert.equal(model.paper.cells.E12.raw,465600)
  assert.equal(model.paper.cells.F7.raw,23500)
  assert.equal(model.formulaCache.G12,666600)
  assert.equal(model.formulaCache.G7,26000)
  assert.equal(model.formulaCache.E15,465600)
  assert.equal(model.formulaCache.F15,23500)
  assert.equal(model.formulaCache.G116,465600)
  assert.equal(model.formulaCache.G191,23500)
  assert.doesNotMatch(model.issues.join(' '),/상단 수입|상단 지출/)
})
test('재열기 후 이전 명세와 일치한 합계만 수정하고 직접 입력·오래된 잔액·수식은 유지한다',async()=>{
  const current=overrides=>simulatedJournal(simulationDay,{A42:'국민1',G42:345600,A43:'국민1',G43:120000,E12:465600,...overrides})
  assert.deepEqual((await simulateInputs(current(),{G42:300000})).derived,{E12:420000})
  assert.deepEqual((await simulateInputs(current(),{G43:''})).derived,{E12:345600})
  assert.deepEqual((await simulateInputs(current(),{G42:300000,E12:398000})).derived,{})
  for(const override of [{E12:1234},{E12:formula('SUM(G42:G43)',465600)},{G124:5000},{A13:'국민1(지출)'}]){
    assert.deepEqual((await simulateInputs(current(override),{G42:300000})).derived,{})
  }
  assert.deepEqual((await simulateInputs(current(),{G42:300000},1)).derived,{})
})
test('계정이 비었거나 이름이 충돌하는 행은 위 행의 계정으로 추측하지 않는다',async()=>{
  const prev=simulatedJournal('2026-12-28')
  const {derived,model}=await simulateInputs(prev,{A42:'국민1',G42:100,G43:50,A44:'국민1(지출)',G44:40})
  assert.deepEqual(derived,{E12:100})
  assert.match(model.issues.join(' '),/A43, A44/)
  const movement=await simulateInputs(prev,{A42:'국민1',G42:100,A124:'국민1',G124:200})
  assert.deepEqual(movement.derived,{})
  assert.match(movement.model.issues.join(' '),/예금대체 내역/)
})

const businessMonth=(input={})=>({
  ...sheet({
    A5:'자금현황 2026년 11월 01일 ~ 2026년 11월 30일',
    G6:'전일잔액',K6:'수입',O6:'지출',S6:'금일잔액',
    A7:'현금',G7:10,S7:formula('G7+K7-O7',10),
    A8:'국민은행',G8:30,K8:40,O8:3,S8:formula('G8+K8-O8',67),
    A9:'총계',G9:40,K9:formula('SUM(K7:N8)',40),O9:formula('SUM(O7:R8)',3),S9:formula('SUM(S7:V8)',77),
    A18:'수입내역',A20:'국민',C20:serial('2026-11-26'),G20:'지난 수입',K20:'이전 내역',S20:40,
    S24:formula('SUM(S20:V23)',40),
    A28:'지출내역',A30:'국민',C30:serial('2026-11-28'),G30:'과거 지출',S30:formula('2+1',3),
    S34:formula('SUM(S30:V33)',3),...input
  }),
  '!merges':['A20:B22','A30:B32'].map(r=>XLSX.utils.decode_range(r))
})
const monthPair=(overrides={})=>book({'2026.11':businessMonth(),'2026.12':businessMonth({
  C21:serial(simulationDay),G21:'당월 수입',S21:88000,...overrides
})})
test('월별 이월은 확인 전 과거 거래와 잔액을 보존하고 승인 후 당월 거래만 유지한다',async()=>{
  for(const site of [1,3]){
    const wb=monthPair(),tab='2026.12'
    const unconfirmed=await simulateLedger(wb,tab,{},site,'2026-12-30')
    assert.equal(unconfirmed.model.staleMonth.rows,2)
    assert.ok(unconfirmed.model.staleMonth.clear.includes('S30'))
    assert.equal(unconfirmed.model.resetMonth,undefined)
    assert.deepEqual(unconfirmed.patch,{})
    const confirmed=await simulateLedger(wb,tab,{},site,'2026-12-30',true)
    const {patch,model}=confirmed
    assert.equal(model.staleMonth,undefined)
    assert.ok(model.resetMonth.includes('S30'))
    assert.ok(!model.resetMonth.includes('S21'))
    assert.equal(patch.S30,'')
    assert.equal(patch.S21,undefined)
    assert.equal(patch.K8,88000)
    assert.equal(patch.O8,'')
    assert.equal(patch.G8,67)
    assert.equal(patch.G9,77)
    assert.match(patch.A5,/2026년 12월 31일/)
    assert.equal(model.formulaCache.S8,88067)
    assert.equal(model.formulaCache.S24,88000)
    assert.equal(model.formulaCache.S34,0)
    const next=await simulateLedger(wb,tab,{S20:90000,S30:9999},site,'2026-12-30',true)
    assert.equal(next.patch.S20,90000)
    assert.equal(next.patch.S30,9999)
    assert.equal(next.patch.C20,serial('2026-12-30'))
    assert.equal(next.patch.C30,serial('2026-12-30'))
    assert.equal(next.patch.K8,178000)
    assert.equal(next.patch.O8,9999)
    assert.equal(next.model.formulaCache.S8,168068)
    assert.equal(wb.Sheets[tab].S30.f,'2+1')
    assert.equal(wb.Sheets['2026.11'].S20.v,40)
  }
})
test('수정된 전월 복제 행이나 금액이 다르면 과거 내역 정리를 허용하지 않는다',async()=>{
  for(const changed of [{K20:'직접 수정'},{S20:100},{G8:9000},{K8:320},{S30:formula('O8',3)}]){
    const out=await simulateLedger(monthPair(changed),'2026.12',{},3,'2026-12-30',true)
    assert.equal(out.model.resetMonth,undefined)
    assert.equal(out.model.staleMonth,undefined)
    assert.deepEqual(out.patch,{})
  }
})
const currentMonth=(overrides={})=>book({'2026.12':businessMonth({
  A5:'자금현황 2026년 12월 01일 ~ 2026년 12월 31일',
  C20:serial(simulationDay),C30:serial('2026-12-30'),...overrides
})})
test('월별 명세는 병합 계정 안에서만 합산하고 직접 입력과 불일치 금액은 보호한다',async()=>{
  const enter=(input,overrides)=>simulateLedger(currentMonth(overrides),'2026.12',input,1,'2026-12-31')
  const next=await enter({S21:900,S31:37})
  assert.equal(next.patch.K8,940)
  assert.equal(next.patch.O8,40)
  assert.equal(next.model.formulaCache.S8,930)
  assert.equal(next.patch.C21,serial('2026-12-31'))
  assert.equal((await enter({S23:900})).patch.K8,undefined)
  assert.equal((await enter({S21:900},{K8:15})).patch.K8,undefined)
  assert.equal((await enter({S21:900,K8:125})).patch.K8,125)
  assert.equal((await enter({S21:900,C21:'2027-01-04'})).patch.K8,undefined)
  assert.equal((await enter({S21:900},{K8:formula('S20',40)})).patch.K8,undefined)
})
test('상가와 아키디컬의 1월 장부는 12월 마감액을 이월하고 이전 거래와 상수식을 제거한다',async()=>{
  for(const site of [1,3]){
    const out=await simulateLedger(currentMonth(),'2026.12',{S21:55000,S31:10000},site,'2027-01-04')
    assert.equal(out.model.copyTo,'2027.01')
    assert.equal(out.patch.G8,67)
    assert.equal(out.patch.G9,77)
    assert.match(out.patch.A5,/2027년 01월 01일 ~ 2027년 01월 31일/)
    assert.equal(out.patch.C21,serial('2027-01-04'))
    assert.equal(out.patch.S20,'')
    assert.equal(out.patch.S30,'')
    assert.equal(out.patch.K8,55000)
    assert.equal(out.patch.O8,10000)
    assert.equal(out.model.formulaCache.S8,45067)
    assert.equal(out.model.formulaCache.S9,45077)
  }
})
test('병원 12월 마감 후 다음 해 첫 업무일은 마지막 계정별 잔액을 사용한다',async()=>{
  const ws=simulatedJournal('2026-12-31',{A42:'국민1',G42:465600,E12:465600,A146:'기업5',G146:23500,F7:23500})
  const {model,patch}=await simulateLedger(book({'12.31':ws}),'12.31',{G42:10000,A146:'기업5',G146:1000},2,'2027-01-04')
  assert.equal(model.copyTo,'01.04')
  assert.equal(patch.D12,665600)
  assert.equal(patch.D7,26500)
  assert.equal(model.formulaCache.G12,675600)
  assert.equal(model.formulaCache.G7,25500)
})
