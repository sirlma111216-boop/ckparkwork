'use strict'
const {test}=require('node:test')
const assert=require('node:assert/strict')
const fs=require('node:fs'),vm=require('node:vm')
const XLSX=require('../public/vendor/xlsx.full.min.js')
const ctx=vm.createContext({XLSX,FormDrivers:{}})
ctx.self=ctx
for(const src of ['forms-daily','sheet-items','sheet-calc','sheet-model','sheet-view','forms-grid',
  'flow-source','flow-report','flow-monthly','entry-guide']){
  vm.runInContext(fs.readFileSync(require.resolve('../public/'+src+'.js'),'utf8'),ctx)
}
const driver=ctx.FormDrivers.ledger,guide=ctx.EntryGuide
const day='2026-12-29',serial=d=>Date.parse(d)/86400000+25569
const fx=f=>({t:'n',v:0,f})
const cell=v=>typeof v==='object'?v:{t:typeof v==='number'?'n':'s',v}
const cells=values=>Object.fromEntries(Object.entries(values).map(([k,v])=>[k,cell(v)]))
const book=Sheets=>({Sheets,SheetNames:Object.keys(Sheets)})
const ledger=()=>book({'12.29':cells({
  D3:serial(day),E4:'수 입',F4:'지 출',A5:'현 금 (1)',A7:'기업5(지출)',A12:'국민1(수입)',
  A15:'예금계',E15:fx('SUM(E6:E14)'),F15:fx('SUM(F6:F14)'),
  A20:'국민1',B20:'카드수입',G24:fx('SUM(G20:G22)'),G27:fx('SUM(G25:G26)'),
  A28:'지출 내역',G34:fx('SUM(G30:G32)'),G37:fx('SUM(G35:G36)')
})})
async function viewOf(wb=ledger(),changes=[]){
  const g=Object.create(vm.runInContext('FormGrid.prototype',ctx))
  const v=Object.create(vm.runInContext('SheetView.prototype',ctx))
  const sheet=wb.SheetNames[0],ws=wb.Sheets[sheet]
  const input=g.input={code:'ledger',g:2,wb,day,sheet,sources:{}}
  g.sheet=sheet
  g.edits=new Map(changes.map(e=>[g.key(e),e]))
  const value=(s,a)=>changes.find(e=>e.addr===a)?.raw??ws[a]?.v
  const model=g.model=driver({...input,edits:changes,value,cell:(s,addr,type='text',suggest,reason,constant)=>({
    sheet:s,addr,type,suggest,reason,value:type==='date'?day:value(s,addr)??'',original:ws[addr]?.v??'',locked:!!ws[addr]?.f&&!constant
  })})
  v.p=model.paper=await ctx.SheetModel.project(input,model,{edits:changes})
  ctx.SheetItems.prepare(wb,model,changes,model.rowGroups)
  Object.assign(v,{entries:g.cells,g,clocks:new Set(),readonly:false})
  return v
}
const byRole=(v,r)=>v.p.groups.find(g=>g.role===r)
const income={account:'국민1',kind:'병원비 계좌수입',detail:'가상 외래',amount:'41,500원'}
const expense={account:'기업5',category:'소모품비',payee:'가상상점',detail:'복사용지',bank:'001-23',amount:'3200',note:'가상 거래'}
function apply(v,result){
  for(const {c,value} of result.changes)v.g.set(c,value,'직접 입력')
}
const editsOf=v=>[...v.g.edits.values()]
const addressMap=edits=>Object.fromEntries(edits.map(e=>[e.addr,e.raw]))
test('one detail row per transaction feeds ledger, daily report and monthly income and expense totals',async()=>{
  const v=await viewOf(),wb=v.g.input.wb,ws=wb.Sheets['12.29']
  const a=guide.plan(v,byRole(v,'income'),income,21)
  const b=guide.plan(v,byRole(v,'expense'),expense,30)
  assert.equal(v.g.edits.size,0,'cancellation before submission leaves the form untouched')
  apply(v,a)
  apply(v,b)
  const edits=editsOf(v)
  assert.deepEqual(addressMap(edits),{A21:'국민1',B21:'병원비 계좌수입',D21:'가상 외래',G21:41500,
    A30:'기업5',B30:'소모품비',D30:'가상상점',E30:'복사용지',G30:3200,H30:'001-23',J30:'가상 거래'})
  const totals=driver.accounts(v.g.input,v.g.model,edits)
  assert.deepEqual(addressMap(totals.edits),{E12:41500,F7:3200})
  const updated=await viewOf(wb,[...edits,...totals.edits])
  const cache=updated.g.model.formulaCache
  assert.deepEqual([cache.G24,cache.G34,cache.E15,cache.F15],[41500,3200,41500,3200])
  Object.assign(ws,cells(addressMap([...edits,...totals.edits])))
  const source=ctx.FlowSource.read({wb,day})
  assert.equal(source.valid,true)
  assert.equal(source.holdExpenses,false)
  assert.equal(source.reportIncome.bank,41500)
  assert.equal(source.expenses[0].amount,3200)
  const report=book({'12.29':cells({B2:'총무과 일일 보고서',E5:serial(day),C18:'병원비 계좌수입',C19:'병원비 현금수입',
    C20:'카드수입',C21:'간병비',C22:'기타수입',D23:fx('SUM(D18:D22)'),D28:fx('SUM(D25:D27)'),E36:fx('SUM(E33:E35)')})})
  const r=ctx.FlowReport.plan({wb:report,day,source})
  assert.equal(r.valid,true)
  assert.equal(r.formulaCache.D23,41500)
  assert.equal(r.formulaCache.D28,3200)
  const monthly=book({
    '수입 2026.12':cells({A5:'입금일',J6:'양방',J7:'내역',K7:'금액',M6:'카드',N5:'간병비',A8:serial(day)}),
    '지출 2026.12':cells({B4:'지출일',C4:'거래처',D4:'내역',E4:'금액',F4:'계정과목',E9:fx('SUM(E5:E8)')})
  })
  const m=ctx.FlowMonthly.plan({wb:monthly,day,source}),out=addressMap(m.edits)
  assert.equal(m.valid,true)
  assert.deepEqual([out.K9,out.E5,out.F5,out.C5,out.D5],[41500,3200,'소모품비','가상상점','복사용지'])
})
test('the guide skips reserved templates, merged followers, formulas and rows outside SUM',async()=>{
  const wb=ledger(),s=wb.Sheets['12.29']
  s['!merges']=[XLSX.utils.decode_range('B21:D21')]
  s.I30=fx('1+1')
  s.J31=cell('유지할 비고')
  const v=await viewOf(wb)
  assert.equal(guide.inspect(v,byRole(v,'income')).r,22)
  assert.equal(guide.inspect(v,byRole(v,'expense')).r,32)
  v.p.cells.I32={f:'A30'}
  assert.ok(guide.inspect(v,byRole(v,'expense')).reason)
  assert.throws(()=>guide.plan(v,byRole(v,'expense'),expense,33))
  assert.equal(v.g.edits.size,0)
})
test('unrecognized, read-only and ambiguous data cannot be staged as a valid transaction',async()=>{
  const wb=ledger()
  wb.Sheets['12.29'].A6=cell('국민1(중복)')
  const v=await viewOf(wb),i=byRole(v,'income'),e=byRole(v,'expense')
  assert.throws(()=>guide.plan(v,i,income,21))
  for(const amount of ['0','-1','1,2','100만원','1.5','+30','1e2','99999999999999999']){
    assert.throws(()=>guide.plan(v,e,{...expense,amount},30))
  }
  assert.throws(()=>guide.plan(v,e,{...expense,payee:''},30))
  assert.throws(()=>guide.plan(v,e,{...expense,category:'예금대체'},30))
  assert.equal(guide.inspect(v,{...e,inferred:true}),undefined)
  v.readonly=true
  assert.equal(guide.inspect(v,e),undefined)
  assert.equal(v.g.edits.size,0)
})
test('stale selection is rejected and same-day duplicate leads to a separate confirmation',async()=>{
  const v=await viewOf(),group=byRole(v,'expense')
  apply(v,guide.plan(v,group,expense,30))
  assert.throws(()=>guide.plan(v,group,expense,30))
  assert.equal(guide.plan(v,group,expense,31).duplicate,30)
  assert.equal(guide.plan(v,group,{...expense,amount:'800'},31).duplicate,undefined)
  assert.equal(editsOf(v).some(e=>e.addr==='G31'),false)
})
