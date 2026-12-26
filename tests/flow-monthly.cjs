'use strict'
const {test}=require('node:test')
const assert=require('node:assert/strict')
const fs=require('node:fs'),vm=require('node:vm')
const self={}
vm.runInNewContext(fs.readFileSync(require.resolve('../public/flow-monthly.js'),'utf8'),{self})
const {plan}=self.FlowMonthly
const day='2032-02-28',serial=Date.parse(day)/86400000+25569
const inc='수입(2032.02)',exp='지출(2032.02)'
const row=(values)=>Object.fromEntries(Object.entries(values).map(([a,v])=>[a,typeof v==='object'?v:{t:typeof v==='number'?'n':'s',v}]))
function workbook(){
  const s=row({
    A1:'병원 수입내역',A2:'2032.02',A5:'입금일',J6:'양방',J7:'내역',K7:'금액',M6:'카드',N5:'간병비',B5:'건강보험(의보)',C5:'의료급여',
    A8:serial,A10:serial+1,Q8:{t:'n',f:'K8+K9+M8+N8',v:0}
  })
  s['!merges']=[{s:{r:7,c:12},e:{r:8,c:12}}]
  const e=row({
    A1:'병원 지출내역',A2:'2032년 2월',A4:'번호',B4:'지출일',C4:'거래처',D4:'내역',E4:'금액',F4:'계정과목',
    A5:1,B5:serial-1,A6:2,B6:serial,A7:3,A8:4,A9:'합계',E9:{t:'n',f:'SUM($E$5:$E$8)',v:0}
  })
  return {SheetNames:[inc,exp],Sheets:{[inc]:s,[exp]:e}}
}
const charge=(id='G30',amount=100)=>({id,amount,category:'소모품',payee:'가상상점',memo:'종이'})
function input(){
  return {day,wb:workbook(),source:{
    income:{bank:100,cash:30,card:150,care:80,other:70},
    receipts:[{type:'other',category:'건강보험',amount:35},{type:'other',category:'건강보험',amount:15},{type:'other',category:'의료급여',amount:20}],
    expenses:[charge(),charge('G31',40)]
  }}
}
function apply(ctx){
  const out=plan(ctx)
  assert.equal(out.valid,true)
  for(const {sheet,addr,raw} of out.edits){
    assert.ok(!ctx.wb.Sheets[sheet][addr]?.f)
    ctx.wb.Sheets[sheet][addr]={v:raw,t:typeof raw==='number'?'n':'s'}
  }
  ctx.previous={records:out.records}
  return out
}
test('monthly income pairs, government categories, manual date slots, expenses and idempotence',()=>{
  const ctx=input(),r=apply(ctx),s=ctx.wb.Sheets[inc],e=ctx.wb.Sheets[exp]
  assert.equal(r.issues.length,0)
  assert.deepEqual([s.K8.v,s.K9.v,s.M8.v,s.N8.v,s.B8.v,s.C8.v],[30,100,150,80,50,20])
  assert.deepEqual([e.B6.v,e.C6.v,e.D6.v,e.E6.v,e.F6.v],[serial,'가상상점','종이',100,'소모품'])
  assert.equal(e.B7.v,serial)
  assert.equal(e.E7.v,40)
  assert.equal(e.E5,undefined)
  assert.equal(plan(ctx).edits.length,0)
})
test('source changes and removals only affect the rows the app wrote',()=>{
  const ctx=input(),s=ctx.wb.Sheets[inc],e=ctx.wb.Sheets[exp]
  apply(ctx)
  ctx.source.income.cash=null
  ctx.source.income.bank=211
  ctx.source.expenses=[charge('G30',103)]
  apply(ctx)
  assert.deepEqual([s.K8.v,s.J8.v,s.K9.v,e.E6.v,e.E7.v,e.B7.v],['','',211,103,'',''])
  ctx.source.expenses=[]
  ctx.source.income.other=null
  ctx.source.receipts=[]
  apply(ctx)
  assert.deepEqual([e.B6.v,e.E6.v,s.B8.v,s.C8.v],[serial,'','',''])
  assert.equal(plan(ctx).edits.length,0)
})
test('manual expense and income, formula cells and occupied note columns are preserved',()=>{
  const ctx=input(),s=ctx.wb.Sheets[inc],e=ctx.wb.Sheets[exp]
  Object.assign(s,row({K8:30,K9:76,M8:{f:'5+35',v:40,t:'n'},J9:'수기 표기'}))
  Object.assign(e,row({C6:'가상상점',D6:'종이',E6:100,F6:'소모품',G7:'비고',E8:{f:'0',v:0,t:'n'}}))
  const r=apply(ctx)
  assert.ok(r.issues.length>=3)
  assert.ok(!r.edits.some(x=>x.sheet===exp))
  assert.equal(s.K9.v,76)
  assert.equal(s.M8.f,'5+35')
  assert.equal(Object.hasOwn(r.records,day+':income:cash'),false)
  assert.equal(Object.hasOwn(r.records,day+':expense:G30'),false)
})
test('holds and manual interventions preserve earlier history',()=>{
  const ctx=input(),e=ctx.wb.Sheets[exp],s=ctx.wb.Sheets[inc]
  apply(ctx)
  ctx.source.holdExpenses=true
  ctx.source.expenses=[]
  ctx.source.holdTypes=['care','other']
  ctx.source.income.care=null
  ctx.source.income.other=null
  ctx.source.receipts=[]
  const r=apply(ctx)
  assert.equal(r.edits.length,0)
  assert.ok(r.records[day+':expense:G30'])
  s.N8.v=500
  e.D6.v='외부에서 바꿈'
  ctx.source.holdExpenses=false
  ctx.source.holdTypes=[]
  const next=apply(ctx)
  assert.ok(next.issues.length>=2)
  assert.equal(s.N8.v,500)
  assert.equal(e.D6.v,'외부에서 바꿈')
  assert.equal(e.E7.v,40)
})
test('reject duplicate dates, duplicate tabs, unrelated periods and bad sum areas',()=>{
  const ctx=input(),s=ctx.wb.Sheets[inc],e=ctx.wb.Sheets[exp]
  const refuse=()=>{const r=plan(ctx);assert.equal(r.valid,false);assert.equal(r.edits.length,0)}
  s.A10.v=serial;refuse()
  s.A10.v++
  ctx.wb.SheetNames.push(inc);refuse()
  ctx.wb.SheetNames.pop()
  s.A2.v='2032.01';refuse()
  s.A2.v='2032.02'
  e.E9.f='SUM(E5:E12)';refuse()
})
test('another date uses empty rows only, ambiguous other income held',()=>{
  const ctx=input(),e=ctx.wb.Sheets[exp]
  apply(ctx)
  ctx.day='2032-02-29'
  ctx.source.expenses=[charge('G30',70)]
  ctx.source.receipts=[{type:'unknown',category:'분류 필요',amount:70}]
  const next=apply(ctx)
  assert.ok(next.issues.some(v=>v.includes('기타 수입')))
  assert.deepEqual([e.B8.v,e.E8.v,e.E6.v,e.E7.v],[serial+1,70,100,40])
  assert.equal(ctx.wb.Sheets[inc].B10,undefined)
  assert.equal(plan(ctx).edits.length,0)
})
