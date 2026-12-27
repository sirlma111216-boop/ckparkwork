'use strict'
const test=require('node:test')
const assert=require('node:assert/strict')
global.self=global
global.XLSX=require('../public/vendor/xlsx.full.min.js')
require('../public/blocks-vouchers.js')
require('../public/sheet-blocks.js')
const blank={t:'z'}
const sum=f=>({t:'n',f,v:11})
function groups(cells,attrs={}){
  const ws={'!ref':'A1:AF36',...attrs}
  for(const [key,x] of Object.entries(cells))ws[key]=typeof x==='object'?x:{t:'s',v:x}
  const wb={SheetNames:['원본'],Sheets:{원본:ws}}
  const before=JSON.stringify(wb)
  const out=SheetBlocks.detect(wb,{sheet:'원본'},'workbook','other')
  assert.equal(JSON.stringify(wb),before)
  return out
}
test('expense vouchers expose title and formatted amount, not signatures',()=>{
  const g=groups({A1:'문서번호',A3:'작성일자',K1:'지출품의서',A12:'제목',F12:blank,K4:blank,
    C20:'구분',K20:'금액',W20:'비고',C22:blank,K22:blank,W22:blank})
  assert.deepEqual(g.map(t=>[t.inputs,t.rows]),[[['F'],[12]],[['C','K','W'],[22]]])
})
test('expense rows must have an actual record within the original subtotal',()=>{
  const g=groups({A17:'월',B17:'일',C17:'항목명',E17:'거래처명',I17:'금액',A18:blank,I18:blank,
    I20:blank,C21:'합계금액',I21:sum('SUM($I$18:$L$20)'),I22:blank},{'!rows':{19:{hidden:true}}})
  assert.deepEqual(g.map(t=>t.rows),[[18]])
  assert.deepEqual(g[0].keys,['I'])
})
test('tax receipt excludes registration fields and linked copies',()=>{
  const g=groups({A2:'세금계산서',B4:'등록번호',E4:blank,C15:'품목',I15:'규격',L15:'수량',O15:'단가',T15:'공급가액',Z15:'세액',
    C16:'가상 항목',T16:sum('L16*O16'),Z16:sum('T16*0.1'),C17:sum('C16'),A20:'합계금액'})
  assert.deepEqual(g.map(t=>t.inputs),[['C']])
  assert.deepEqual(g[0].rows,[16])
})
test('sales subtotal above original data never creates input beyond prepared rows',()=>{
  const g=groups({F10:'매수',G10:'공급가액',H10:'부가세',K10:'품명',D10:'사업자등록번호',A11:'합계',D12:blank,
    F11:sum('SUM(F12:F20984)'),G11:sum('SUM(G12:G20984)'),H11:sum('SUM(H12:H20984)'),F12:blank,G12:blank,H12:blank,K12:blank})
  assert.deepEqual(g.map(t=>t.rows),[[12]])
  assert.deepEqual(g[0].inputs,['F','G','H','K'])
})
test('payroll attachment includes only counts and amounts',()=>{
  const cells={A12:'대상자',E12:'지급처',H12:'지급내역',H13:'건수',I13:'금액',E15:'합계',D16:blank,E16:blank,H16:blank,I16:blank}
  assert.deepEqual(groups(cells).map(t=>t.inputs),[['H','I']])
  assert.deepEqual(groups(cells,{'!protect':{}}),[])
})
