'use strict'
const test=require('node:test')
const assert=require('node:assert/strict')
global.self=global
global.XLSX=require('../public/vendor/xlsx.full.min.js')
require('../public/blocks-withholding.js')
require('../public/sheet-blocks.js')
function detect(cells,attrs={},kind='tax'){
  const ws={'!ref':'A1:AD100',...attrs}
  for(const [key,v] of Object.entries(cells))ws[key]=typeof v==='object'?v:{t:typeof v==='string'?'s':'n',v}
  const wb={SheetNames:['원본'],Sheets:{원본:ws}}
  const before=JSON.stringify(wb)
  const out=SheetBlocks.detect(wb,{sheet:'원본'},kind,kind)
  assert.equal(JSON.stringify(wb),before)
  return out
}
test('payroll signatures are reference headings, not writable names',()=>{
  const [g]=detect({B4:'성명',C4:'수령확인(서명)',B5:'가',B6:'나',C12:'수령확인(서명)'},{},'payroll')
  assert.deepEqual(g.points,['C4','C12'])
  assert.ok(g.readOnly)
  assert.deepEqual(g.inputs,[])
})
test('tax table points use visible brackets only',()=>{
  const [g]=detect({A3:'월급여액(천원)',C3:'공제대상 가족의 수',A6:1,A7:2,A8:3},{'!rows':{6:{hidden:true}}},'payroll')
  assert.deepEqual(g.points,['A6','A8'])
  assert.ok(g.readOnly)
})
test('settlement points to final tax rather than hidden salaries or names',()=>{
  const [g]=detect({B1:'사원코드',J1:'총급여',Z1:'결정소득세',AD1:'차감세액',B5:'가',J4:19,AD4:9,AD5:8,AD7:7},{'!cols':{9:{hidden:true}}})
  assert.deepEqual(g.points,['AD4','AD7'])
  assert.ok(g.readOnly)
})
test('only existing numeric cells supported by matching sums are editable',()=>{
  const [g]=detect({B1:'연말정산',C3:'소득세',D3:'지방소득세',B13:'계',B4:'가',C4:20,C5:{t:'n',v:3,f:'1+2'},D4:10,C13:{t:'n',v:23,f:'SUM(C4:C12)'},D13:{t:'n',v:10,f:'SUM(D4:D6)'}})
  assert.deepEqual(g.inputs,['C'])
  assert.deepEqual(g.rows,[4])
})
