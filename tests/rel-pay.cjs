'use strict'
const test=require('node:test'),assert=require('node:assert/strict')
global.self=global
global.XLSX=require('../public/vendor/xlsx.full.min.js')
global.FormDrivers={}
for(const name of ['forms-pay','sheet-calc','rel-pay','rel-core'])require('../public/'+name+'.js')
function doc(k,fields,attrs={},name='원본'){
  const ws={'!ref':'A1:Z25'}
  for(const [key,v] of Object.entries(fields)){
    if(v==null)continue
    ws[key]=typeof v==='object'?v:typeof v==='number'?{t:'n',v}:{t:'s',v}
  }
  return {id:k,k,g:2,ym:'2030-12',wb:{SheetNames:[name],Sheets:{[name]:ws}},...attrs}
}
function run(source,target,edit){
  const sheet=source.wb.SheetNames[0]
  const changes=Object.entries(edit).map(([addr,before])=>({sheet,addr,before,raw:source.wb.Sheets[sheet][addr].v}))
  const initial=JSON.stringify([source,target])
  const plan=RelPay.plan({source,target,changes,ym:source.ym})
  const safe=RelCore.protect(target,plan,source.id)
  assert.equal(JSON.stringify([source,target]),initial)
  assert.doesNotMatch(JSON.stringify(safe),/가상직원|사원코드|\d{12}/)
  return safe.edits.map(x=>[x.addr,x.raw])
}
const f=(f,v=0)=>({f,t:'n',v})
const id='9'.repeat(13)
const pay=(extra={})=>doc('carePay',{B2:'성명',C2:'근무일',G2:'차인지급액',H2:'주민번호',
  B3:'가상직원',C3:'10',D3:50,E3:44,G3:f('C3*E3',111),H3:id,...extra})
const filing=(extra={})=>doc('carePay',{B4:'성명',C4:'주민등록번호',E4:'산정액',F4:'원천징수액',B6:'가상직원',C6:id,
  E6:400,I6:f('E6+H6'),J6:f('E6/0.967'),...extra},{id:'filing'})
test('care filing calculates the exact net payment and rejects duplicate IDs or independent edits',()=>{
  assert.deepEqual(run(pay(),filing(),{E3:40}),[['E6',440]])
  for(const wrong of [{C6:'1'.repeat(13)},{B6:'다른직원'},{B8:'가상직원',C8:id},{E6:399},{J6:f('J7')},{E6:f('A1')}]){
    assert.deepEqual(run(pay(),filing(wrong),{E3:40}),[])
  }
  assert.deepEqual(run(pay({H4:id}),filing(),{E3:40}),[])
  assert.deepEqual(run(pay({C3:33}),filing(),{E3:40}),[])
  assert.deepEqual(run(pay(),{...filing(),ym:'2031-01'},{E3:40}),[])
  assert.deepEqual(run(pay(),{...filing(),g:1},{E3:40}),[])
})
test('individual shift marks require corroborating day count and rate',()=>{
  const calendar=doc('careWork',{B2:'간병료',C2:'성명',D2:'근무일수',B4:44,C4:'가상직원',D4:1,E4:'DN',F4:'DN'})
  assert.deepEqual(run(calendar,pay({C3:1}),{E4:''}),[['C3',2]])
  assert.deepEqual(run(calendar,pay({C3:2}),{E4:''}),[])
})
const wage=(extra={})=>doc('payroll',{H1:'2030년 12월 급여대장',A6:'사원번호',B6:'성명',C6:'기본급',
  N6:'소득세',O6:'지방소득세',I8:'지급합계',O7:'공제합계',O8:'차인지급액',A9:'123',B9:'가상직원',C9:1100,
  N9:33,O9:2,I11:1100,O10:35,O11:1065,A12:'합계',N12:33,O12:2,I14:1100,O13:35,O14:1065,...extra})
test('December withholding amounts update January cover without copying gross amounts or overwriting formulas',()=>{
  const cover=(extra={})=>doc('tax',{A2:'2031년 1월 10일 신고',A5:'12월 귀속',B7:'근로소득',C8:'인원수',D8:'총급여액',E8:'소득세',F8:'주민세',
    C9:1,D9:777,E9:25,F9:2,...extra})
  assert.deepEqual(run(wage(),cover(),{N9:25}),[['E9',33]])
  assert.deepEqual(run(wage(),{...cover(),ym:'2031-01'},{N9:25}),[['E9',33]])
  assert.deepEqual(run(wage(),{...cover(),ym:'2031-02'},{N9:25}),[])
  assert.deepEqual(run(wage(),cover({A5:'11월 귀속'}),{N9:25}),[])
  assert.deepEqual(run(wage(),cover({E9:f('C9')}),{N9:25}),[])
  assert.deepEqual(run(wage({N12:50}),cover(),{N9:25}),[])
  assert.deepEqual(run(wage(),cover(),{C9:1000}),[])
})
test('transfer requires a verified person and recalculated net; never emit account fields',()=>{
  const bank=extra=>doc('transfer',{A1:'사번',B1:'성명',C1:'은행명',D1:'계좌번호',E1:'지급액',A2:'123',B2:'가상직원',
    C2:'은행',D2:'000-1234-000',E2:965,...extra})
  assert.deepEqual(run(wage(),bank(),{O11:965}),[['E2',1065]])
  assert.deepEqual(run(wage({O11:5}),bank(),{O11:965}),[])
  assert.deepEqual(run(wage({C9:999}),bank(),{O11:965}),[])
  assert.deepEqual(run(wage(),bank({A2:''}),{O11:965}),[])
  assert.deepEqual(run(wage(),bank({A2:'999'}),{O11:965}),[])
  assert.deepEqual(run(wage(),bank({A3:'456',B3:'타인',C3:'은행',D3:'000-1234-000'}),{O11:965}),[])
})
test('personnel event copies only the changed position into the correct month',()=>{
  const a={B3:'성명',C3:'부서',D3:'직위',E3:'입사일',F3:'주민번호',B4:'가상직원',C4:'부서1',D4:'직위1',E4:'2030.12.03',F4:id}
  const source=doc('staff',a,{},'2030.12')
  assert.deepEqual(run(source,doc('staff',{...a,D4:'직위0'},{id:'files'}),{D4:'직위0'}),[['D4','직위1']])
  assert.deepEqual(run(source,doc('staff',{...a,D4:'직위0',F4:'2'.repeat(13)},{id:'files'}),{D4:'직위0'}),[])
  assert.deepEqual(run(doc('staff',{...a,B5:'가상직원',E5:a.E4,F5:id}),doc('staff',{...a,D4:'직위0'},{id:'files'}),{D4:'직위0'}),[])
  assert.equal(RelPay.accept({...source,ym:'0000-00'},{...source,id:'files',ym:'0000-00'}),false)
  assert.equal(RelPay.period({source,changes:[{sheet:'2030.12'}],ym:'2030-11'}),'2030-12')
})
test('attendance and insurance data propagate explicit input columns only',()=>{
  const pay=doc('payroll',{A1:'사번',B1:'성명',C1:'기본급',D1:'건강보험료',E1:'근무일수',A2:'003',B2:'가상직원',C2:600,D2:40,E2:16})
  const data={A1:'사번',B1:'성명',C1:'건강보험료',D1:'근무일수',A2:'003',B2:'가상직원',C2:50,D2:18}
  assert.deepEqual(run(doc('attendance',data),pay,{C2:40,D2:16}),[['E2',18]])
  assert.deepEqual(run(doc('insurance',data),pay,{C2:40,D2:16}),[['D2',50]])
})
test('retirement contribution only flows from matching roster to employer column',()=>{
  const src=doc('pension',{A2:'2030년12월분',A4:'성명',B4:'전월',C4:'부담금',A5:'가상직원',C5:110,A6:'가상가',C6:120})
  const dst=doc('pension',{A12:'성명',B12:'주민번호',C13:'기업부담금',A14:'가상직원',B14:id,C14:90,D14:9,A15:'가상가',B15:'8'.repeat(13),C15:120},{id:'deposit'})
  assert.deepEqual(run(src,dst,{C5:90}),[['C14',110]])
  assert.deepEqual(run(src,{...dst,ym:'2030-11'},{C5:90}),[])
})
