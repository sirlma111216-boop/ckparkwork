'use strict'
const assert=require('node:assert/strict')
const {test}=require('node:test')
global.self=global
const X=global.XLSX=require('../public/vendor/xlsx.full.min.js')
require('../public/blocks-people.js')
require('../public/sheet-blocks.js')
const f=n=>({t:'n',f:'1+'+(n-1),v:n})
function groups(kind,cells){
  const ws={'!ref':'A1:AZ50'}
  for(const [k,v] of Object.entries(cells))
    ws[k]=typeof v==='object'?v:{t:typeof v==='number'?'n':'s',v}
  const wb={SheetNames:['기록'],Sheets:{기록:ws}}
  return SheetBlocks.detect(wb,{sheet:'기록'},'workbook',kind)
}
test('print-only pay slips navigate to calculated amounts, not personal fields',()=>{
  const cells={C7:'성명',J7:'부서',C8:'직급',J8:'입사일',J18:'공제합계',J19:f(50),
    S7:'성명',Z7:'부서',S8:'직급',Z8:'입사일',Z18:'공제합계',Z19:f(25)}
  const g=groups('payroll',cells)
  assert.equal(g.length,2)
  assert.ok(g.every(x=>x.readOnly&&x.role==='reference'))
  assert.deepEqual(g.map(x=>x.focus),['J','Z'])
  assert.equal(groups('payroll',{...cells,'!protect':{}}).length,0)
  assert.equal(groups('payroll',{...cells,'!rows':{18:{hidden:true}}}).length,0)
})
test('attendance cross tabs expose only valid visible formula results',()=>{
  const g=groups('attendance',{B6:'지각',B7:'조퇴',D6:'지각',D7:'조퇴',C6:f(2),C7:f(3),E6:f(4),E7:f(1),
    '!cols':{4:{hidden:true}}})
  assert.equal(g.length,2)
  assert.ok(g.every(x=>x.readOnly&&x.focus==='C'))
})
test('attendance exception notes are dated entries with multiline continuations',()=>{
  const g=groups('attendance',{A1:'근태 특이사항',A2:'일자',B2:'내용',A3:'2026-12-02',B3:'예시',B4:'계속 입력',A5:'합계'})
  assert.deepEqual(g[0].rows,[3,4])
  assert.equal(g[0].dateColumn,'A')
  assert.deepEqual(g[0].inputs,['B'])
})
test('retirement pay leaves formulas and identifying columns alone',()=>{
  const g=groups('payroll',{A1:'퇴직급여 중간정산',A10:'일수',A11:'임금내역',A17:'합계',C9:45222,E9:45252,C10:25,E10:20,C11:100,E11:f(20),K11:f(120),C17:f(100)})
  assert.equal(g[0].title,'중간정산 · 임금내역')
  assert.ok(g.some(x=>x.rows.includes(11)&&x.inputs.includes('C')&&!x.inputs.includes('E')))
  assert.ok(g.every(x=>!x.rows.includes(17)))
})
test('multi-tier care fees use calculation inputs, not identity or formula fields',()=>{
  const g=groups('carePay',{B4:'성명',C4:'주민등록번호',E4:'산정액',F5:'소득세',G5:'주민세',A6:1,E6:31,F6:f(1),A7:'합계'})
  assert.deepEqual(g[0].inputs,['E'])
  assert.deepEqual(g[0].rows,[6])
})
test('withholding rows and their repeated tax bands respect totals',()=>{
  const g=groups('tax',{B4:'사원명',C4:'총급여',D5:'소득세',E5:'지방소득세',A6:1,B6:'가상사원',C6:200,D6:10,E6:1,A7:'합계',D7:f(10)})
  assert.deepEqual(g[0].inputs,['C','D','E'])
  assert.deepEqual(g[0].rows,[6])
})
test('legacy room adjustments expose only room amounts',()=>{
  const g=groups('careWork',{A2:'병실',B2:'간병인',D2:'현재간병료',E2:'조정간병료',F2:'최종간병료',A3:100,B3:1,D3:120,E3:10,F3:f(130)})
  assert.deepEqual(g[0].inputs,['D','E'])
  assert.deepEqual(g[0].rows,[3])
})
test('monthly attendance follows weekdays over five weeks, with no summary cells',()=>{
  const cells={}
  for(let j=0;j<7;j++)cells[X.utils.encode_col(j)+4]='일월화수목금토'[j]
  for(let n=1;n<=30;n++){
    const c=X.utils.encode_col((n+1)%7),r=5+2*Math.floor((n+1)/7)
    cells[c+r]=n
    cells[c+(r+1)]='근무'
  }
  const g=groups('attendance',cells)
  assert.equal(g.reduce((s,x)=>s+x.rows.length,0),30)
  assert.ok(g.every(x=>x.dateOffset===-1&&x.focus===x.dateColumn))
})
test('horizontal refund calculation protects totals but permits the tax columns',()=>{
  const g=groups('tax',{D18:'성명',H18:'소득세',L18:'지방세',P18:'환급금액',
    B19:1,D19:'예시',H19:130,L19:13,P19:{f:'SUM(H19:L19)',v:143,t:'n'},
    B20:'소계',H20:f(130),L20:f(13)})
  assert.deepEqual(g[0].inputs,['H','L'])
  assert.deepEqual(g[0].rows,[19])
})
test('side-by-side year-end reporting columns avoid IDs, names, and blank slots',()=>{
  const g=groups('tax',{A3:'번호',B3:'성명',D3:'신고서',G3:'번호',H3:'성명',J3:'신고서',
    A4:1,B4:'예시',G4:2,H4:'예시',A5:3,G5:4})
  assert.deepEqual(g.map(x=>x.focus),['D','J'])
  assert.ok(g.every(x=>x.rows.length===1&&x.rows[0]===4))
})
