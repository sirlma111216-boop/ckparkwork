'use strict'
const {test}=require('node:test')
const assert=require('node:assert/strict')
global.self=global
global.XLSX=require('../public/vendor/xlsx.full.min.js')
require('../public/sheet-items.js')
require('../public/sheet-calc.js')
const q=v=>({t:typeof v==='number'?'n':'s',v})
const f=(f,v)=>({t:'n',v,f})
const book=Sheets=>({Sheets,SheetNames:Object.keys(Sheets)})
const write=(sheet,addr,raw)=>({sheet,addr,raw})
const row={title:'수입',inputs:['A','B','G'],keys:['G'],focus:'B',role:'income',rows:[2,3,4,5]}
test('pick only a unique visible date or month tab for the requested period',()=>{
  const wb=book({'11월':{},'12월':{},'12.21':{},'2027.12.21':{}})
  assert.equal(SheetItems.periodSheet(wb,'2026-12-21'),'12.21')
  assert.equal(SheetItems.periodSheet(wb,'2026-12-22'),'12월')
  assert.equal(SheetItems.periodSheet(wb,'2027-12-21'),'')
  wb.Workbook={Sheets:[{},{},{Hidden:1},{}]}
  assert.equal(SheetItems.periodSheet(wb,'2027-12-21'),'2027.12.21')
})
test('clone ignores carried categories, preserves zero, separates edits and merged group labels',()=>{
  const ws={B2:q('카드수입'),G2:q(12),G4:q(5),'!rows':[{},{},{hidden:true},{hidden:true}],
    '!merges':[XLSX.utils.decode_range('H5:H8')]}
  const wb=book({one:ws})
  const m={sheet:'one',copyTo:'two',clearOnCopy:['G2','G4'],paper:{hiddenRows:[2,3]}}
  SheetItems.prepare(wb,m,[{...write('one','B2','카드수입'),source:'항목 유지'},
    write('one','G3',0),write('one','A4','새 내역')],[row])
  assert.deepEqual(m.rowVisibility,[{sheet:'one',show:[3,4],hide:[2]}])
  assert.equal(m.paper.groups[0].count,1)
  assert.equal(m.paper.groups[0].items[2].partial,true)
  assert.deepEqual(m.paper.hiddenRows,[1])
  assert.equal(ws.G2.v,12)
})
test('unknown templates never erase or collapse inferred rows, even with blank keys',()=>{
  const wb=book({a:{B2:q('기존 항목'),G2:q(1)},b:{'!rows':[{}, {hidden:true}]}})
  const m={sheet:'a',paper:{hiddenRows:[]}}
  SheetItems.prepare(wb,m,[write('a','G2',''),write('b','B2',10)],[{...row,inferred:true}])
  assert.deepEqual(m.rowVisibility,[{sheet:'b',show:[2],hide:[]}])
  assert.equal(m.paper.groups[0].items[0].blank,false)
  assert.equal(m.paper.groups[0].items[0].col,'G')
  assert.equal(m.paper.groups[0].count,0)
})
test('custom range excludes formulas, invalid ranges and merged followers',()=>{
  const ws={D3:f('SUM(D1:D2)',0),'!merges':[XLSX.utils.decode_range('C2:D2')]}
  const groups=SheetItems.custom(ws,[{range:'D1:D4'},{range:'D2:E3'},{range:'D1:D20000'}])
  assert.equal(groups.length,1)
  assert.deepEqual(groups[0].rows,[1,4])
})
test('day-only dates can be matched in multirow logs',()=>{
  const wb=book({a:{A1:q(8),A3:q(22)}}),m={sheet:'a',paper:{hiddenRows:[]}}
  SheetItems.prepare(wb,m,[],[{...row,inferred:true,dateColumn:'A',dateOffset:-1,rows:[2,4]}])
  assert.deepEqual(m.paper.groups[0].items.map(i=>i.day),['08일','22일'])
})
test('recalculate numeric values only in edited monthly sheets',()=>{
  const wb=book({a:{D1:q(1),D2:f('D1+1',2)},b:{G2:q(1),G3:f('SUM(G1:G2)',1)},other:{D1:f('1+1',3)}})
  const totals=SheetItems.totals(wb,{sheet:'a'},[write('a','D1',4),write('b','G2',6)])
  assert.deepEqual(totals,[{sheet:'a',values:{D2:5}},{sheet:'b',values:{G3:6}}])
})
