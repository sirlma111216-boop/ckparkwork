'use strict'
const assert=require('node:assert/strict')
global.self=global
require('../public/day-bank.js')
const day='2025-12-29'
const book=(name,s)=>({SheetNames:[name],Sheets:{[name]:s}})
const cells=obj=>Object.fromEntries(Object.entries(obj).map(([k,v])=>[k,{v,t:typeof v==='number'?'n':'s'}]))
const bank=cells({
  A3:'예금주 : 상가',A4:'계좌번호 : 000-000000-00001',B7:'거래일시',D7:'의뢰인/수취인',F7:'입금',G7:'출금',H7:'잔액',
  B8:day+' 11:22',F8:35000,B9:'2025.12.29 13:10:00',G9:'6,000',B10:'2025-12-30',F10:35000
})
const sheet=cells({
  A2:'상가 경리일보',K6:'수입',O6:'지출',A8:'하나은행',AI8:'000-000000-00001',
  A18:'2. 수입내역',C19:'날짜',S19:'금액',A20:'하나',C21:Date.parse(day)/86400000+25569,S21:35000,
  A30:'3. 지출내역',C31:'날짜',S31:'금액',A32:'하나',C32:day,S32:6000
})
sheet['!merges']=[{s:{r:19,c:0},e:{r:21,c:1}}]
sheet.S25={f:'SUM(S20:V24)'}
sheet.S35={f:'SUM(S32:S34)'}
const run=(changes={},edits={},d=day)=>DayBank.check(book('통장',{...bank,...cells(changes)}),book('2025.12',{...sheet,...cells(edits)}),d,1)
const expect=(r,n,ref)=>{
  assert.equal(r.matched,n)
  assert.equal(r.active,true)
  if(ref)assert.ok(r.issues.some(s=>s.includes(ref)),JSON.stringify(r))
  else assert.deepEqual(r.issues,[])
  assert.doesNotMatch(JSON.stringify(r),/000000|예금주 : 상가|35000|6000/)
}
assert.equal(DayBank.scan(book('통장',bank)),true)
assert.equal(DayBank.scan(book('2025.12',sheet)),false)
assert.equal(DayBank.check(book('2025.12',sheet),null,day,1),null)
assert.equal(run({}, {},'2026-12-29').active,false)
expect(run(),2)
expect(run({F8:25000}),1,'F8')
expect(run({F8:0,G8:35000}),1,'G8')
expect(run({G9:5000}),1,'S32')
expect(run({G9:'잘못된 금액'}),1,'G9')
expect(run({G9:''}),1,'G9')
expect(run({F8:35000,G8:5000}),1,'F8')
expect(run({B11:day,F11:35000}),2,'F11')
expect(run({A4:'계좌번호 : 000-000000-00002'}),0,'계좌번호')
expect(run({A3:'예금주 : 아키디컬'}),0,'사업장')
expect(run({}, {A9:'하나은행',AI9:'000-000000-00002'}),0,'F8')
expect(run({}, {A8:'하나은행1',A9:'하나은행2',AI9:'000-000000-00002',A20:'하나1',A32:'하나2'}),1,'G9')
expect(run({}, {AI8:''}),2)
assert.ok(run({}, {AI8:''}).notes.length)
assert.ok(DayBank.scan(book('구형',cells({A4:'거래일자',D4:'찾으신금액',E4:'맡기신금액',F4:'현재잔액'}))))
assert.ok(DayBank.scan(book('통장',cells({A13:'거래일시',B13:'내용',C13:'출금',D13:'입금',E13:'거래후 잔액',G13:'비고'}))))
console.log('day-bank: statement layouts, exact reconciliation, discrepancies, duplicate rows and account checks passed')
