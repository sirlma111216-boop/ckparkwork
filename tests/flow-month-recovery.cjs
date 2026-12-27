'use strict'
const {test}=require('node:test')
const assert=require('node:assert/strict')
const fs=require('node:fs'),vm=require('node:vm')
const self={}
vm.runInNewContext(fs.readFileSync(require.resolve('../public/flow-monthly.js'),'utf8'),{self})
const {plan}=self.FlowMonthly
const day='2031-12-01',serial=Date.parse(day)/86400000+25569
const cells=values=>Object.fromEntries(Object.entries(values).map(([k,v])=>[k,{v}]))
function fixture(receipts){
  const income=cells({
    A2:'2031.12',A5:'입금일',B5:'건강보험(의보)',C5:'의료급여/건생비',D5:'보훈국비',E5:'장애인',F5:'자보',G5:'산재',
    H5:'본인부담금',H6:'의료기타',H7:'내역',I7:'금액',J6:'양방',J7:'내역',K7:'금액',M6:'카드',N5:'간병비',
    O5:'일반',O7:'내역',P7:'금액',A8:serial,A10:serial+1
  })
  income.Q8={f:'B8+C8+D8+E8+F8+G8+I8+I9+K8+K9+L8+L9+M8+N8+P8+P9',v:0}
  const expense=cells({A2:'2031.12',B4:'지출일',C4:'거래처',D4:'내역',E4:'금액',F4:'계정과목'})
  expense.E8={f:'SUM(E5:E7)',v:0}
  const wb={SheetNames:['income','expense'],Sheets:{income,expense}}
  const source={day,receipts,expenses:[],income:{other:receipts.reduce((n,r)=>n+r.amount,0)}}
  return {wb,day,source,recovery:true}
}
const line=(id,category,amount,memo='',account='')=>({type:'other',id,category,amount,memo,account})
const vaccine=line('G72','보건소',50,'백신 접종비')
const opinion=line('G58','국민건강',20,'의사 소견서')
const insurance=line('G53','건강보험',65)
const interest=line('G35','결산이자',17)
const auto=line('G98','DB손해보험',48,'','하나2')
const values=result=>Object.fromEntries(result.edits.map(e=>[e.addr,e.raw]))
test('recovery aggregates repeated medical and interest rows and preserves both caption columns',()=>{
  const ctx=fixture([vaccine,line('G93','보건소',25,'백신접종비'),opinion,insurance,auto,interest,
    line('G49','결산이자',3),line('G56','보호건생비',32,'의료급여건생비'),line('G101','예금이자',9)])
  const original=JSON.stringify(ctx.wb),result=plan(ctx)
  assert.ok(result.valid)
  assert.equal(result.issues.length,0)
  assert.deepEqual(values(result),{B8:65,C8:32,F8:48,H8:'의사소견서',I8:20,H9:'백신접종비',I9:75,O8:'결산이자',P8:20,O9:'예금이자',P9:9})
  assert.equal(JSON.stringify(ctx.wb),original)
  for(const {sheet,addr,raw} of result.edits)ctx.wb.Sheets[sheet][addr]={v:raw}
  assert.equal(plan(ctx).edits.length,0)
  ctx.previous=result
  ctx.source.receipts[0]={...vaccine,amount:51}
  ctx.source.income.other++
  const again=plan(ctx)
  assert.equal(again.edits.length,0)
  assert.ok(again.issues.length)
})
test('unverified lines cannot block unrelated groups or expose private source text',()=>{
  const ctx=fixture([vaccine,insurance,line('G97','임의적립금',3),line('G109','개인정보반환',4),
    line('G58','국민건강',5,'다른 메모'),{...auto,account:'하나3'}])
  const result=plan(ctx)
  assert.deepEqual(values(result),{H9:'백신접종비',I9:50,B8:65})
  assert.match(result.issues.join(' '),/G97.*G109.*G58.*G98/)
  assert.doesNotMatch(JSON.stringify(result),/임의적립금|개인정보반환/)
})
test('unbalanced detail, source holds and ordinary sync cannot opt into partial recovery',()=>{
  const ctx=fixture([vaccine,insurance])
  assert.equal(plan({...ctx,recovery:false}).edits.length,0)
  assert.equal(plan({...ctx,recovery:'true'}).edits.length,0)
  ctx.source.holdTypes=['other']
  assert.equal(plan(ctx).edits.length,0)
  ctx.source.holdTypes=[]
  ctx.source.income.other++
  const result=plan(ctx)
  assert.equal(result.edits.length,0)
  assert.ok(result.issues.length)
})
test('paired fields respect headers, merges, formulas and occupied or ambiguous slots',()=>{
  for(const block of [
    {H6:{v:'미상'}},{I9:{f:'0',v:''}},{H9:{f:'""',v:''}},{I8:{v:3}},
    {H9:{v:'백신접종비'},H8:{v:'백신접종비'}},
    {'!merges':[{s:{r:7,c:8},e:{r:8,c:8}}]}
  ]){
    const ctx=fixture([insurance,vaccine])
    Object.assign(ctx.wb.Sheets.income,block)
    const result=plan(ctx)
    assert.deepEqual(values(result),{B8:65})
    assert.ok(result.issues.length)
  }
  const ctx=fixture([vaccine])
  ctx.wb.Sheets.income.H8={v:'백신접종비'}
  assert.deepEqual(values(plan(ctx)),{I8:50})
})
