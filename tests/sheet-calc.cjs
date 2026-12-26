'use strict'
const {test}=require('node:test')
const assert=require('node:assert/strict')
const vm=require('node:vm')
const fs=require('node:fs')
const path=require('node:path')
const sandbox={self:{}}
vm.runInNewContext(fs.readFileSync(path.join(__dirname,'../public/sheet-calc.js'),'utf8'),sandbox)
const {create}=sandbox.self.SheetCalc
const n=v=>({v,t:'n'})
const f=(formula,v=999)=>({t:'n',f:formula,v})
const book=Sheets=>({SheetNames:Object.keys(Sheets),Sheets})
const view=(cells,options={})=>{
  const read=create(book({일지:cells}),{sheet:'일지',edits:[{addr:'K7',raw:9}],...options})
  return a=>structuredClone(read('일지',a))
}
const value=value=>({value,stale:false})
const pending={value:999,stale:true}
test('saved values are retained until a local edit; missing caches get evaluated',()=>{
  const cells={A1:n(7),A2:f('A1*2',15),A3:{t:'n',f:'SUM(A1:A2)'},A4:f('UNKNOWN()',11)}
  const read=view(cells,{edits:[]})
  assert.deepEqual(read('A2'),value(15))
  assert.deepEqual(read('A3'),value(22))
  assert.deepEqual(read('A4'),value(11))
  const updated=view(cells,{edits:[{addr:'A1',raw:5}]})
  assert.deepEqual(updated('A2'),value(10))
  assert.deepEqual(updated('A3'),value(15))
  assert.deepEqual(updated('A4'),{value:11,stale:true})
})
test('recalculate input, subtotals and grand total without changing the model',()=>{
  const cells={D5:n(100),E5:n(8),F5:n(2),G5:f('D5+E5-F5'),
    D6:n(200),E6:n(3),F6:n(0),G6:f('=+D6+E6-F6'),G7:f('sum($G$5:$G$6)'),
    G8:f('SUM(G7,G5-G6,5)'),G9:f('SUM($D5:$F6)'),G10:f('IF(G7=311,G7/2,1/0)')}
  const old=JSON.stringify(cells)
  const read=view(cells,{edits:[{addr:'E5',raw:10}]})
  assert.deepEqual(read('G7'),value(311))
  assert.deepEqual(read('G8'),value(221))
  assert.deepEqual(read('G9'),value(315))
  assert.deepEqual(read('G10'),value(155.5))
  assert.equal(JSON.stringify(cells),old)
})
test('regular local references, quoted tabs, absolute references and copy-on-write',()=>{
  const wb=book({"1일 '오전":{A1:n(50),A2:f('20+30',50),A3:f('SUM(A1:A2)'),A4:f("'1일 ''오전'!A3-A3"),A5:f('자료!A2+2')},자료:{A2:n(1)}})
  const read=create(wb,{sheet:"1일 '오전",copyTo:'다음',clearOnCopy:['A1','A2'],edits:[{addr:'A1',raw:20}]})
  assert.equal(read('다음','A1').value,20)
  assert.equal(read('다음','A2').value,'')
  assert.equal(read('다음','A3').value,20)
  assert.equal(read("1일 '오전",'A4').value,80)
  assert.equal(read('다음','A5').value,3)
  assert.equal(wb.Sheets["1일 '오전"].A2.f,'20+30')
})
test('date systems, arithmetic precedence, string conditions and Excel rounding',()=>{
  const read=view({A1:n(60),A2:f('DAY(A1)'),A3:f('MONTH(A1)'),A4:f('YEAR(A1)'),
    B1:f('ROUND(-1.005,2)'),B2:f('ROUNDUP(-121,-2)'),B3:f('ROUNDDOWN(100*3.5%,-1)'),
    B4:f('IF(1+2*3^2=19,ABS(-12),3)'),B5:f('TRUNC(-5.2)+INT(-5.2)'),
    B6:f('IF(Z6="","미입력","입력")')})
  const list=['A2','A3','A4','B1','B2','B3','B4','B5','B6']
  assert.deepEqual(list.map(a=>read(a).value),[29,2,1900,-1.01,-200,0,12,-11,'미입력'])
  assert.deepEqual(view({A1:f('YEAR(0)')},{old:true})('A1'),value(1904))
})
test('ranges ignore text and booleans, clear cells differ from numeric zero',()=>{
  const read=view({A1:n(1),A2:{t:'s',v:'5'},A3:{t:'b',v:true},A4:n(0),A5:n(30),
    E1:f('SUM(A1:A6)'),E2:f('COUNT(A1:A6)'),E3:f('COUNTA(A1:A6)'),E4:f('MIN(A1:A6)'),
    E5:f('MAX(A1:A6)'),E6:f('AVERAGE(A1:A6)')},{edits:[{addr:'A5',raw:''}]})
  assert.deepEqual([1,2,3,4,5,6].map(i=>read('E'+i).value),[1,2,4,0,1,0.5])
})
test('date serials and plain subtotals preserve visible detail without counting nested totals twice',()=>{
  const data={A1:n(7),A2:n(8),A3:f('SUBTOTAL(9,A1:A2)'),A4:n(4),A5:f('SUBTOTAL(109,A1:A4)'),
    B1:f('DATE(1900,2,29)'),B2:f('DATE(2024,3,0)'),B3:f('DATE(1904,1,1)')}
  const read=view(data)
  assert.deepEqual(read('A5'),value(19))
  assert.deepEqual(read('B1'),value(60))
  assert.deepEqual(read('B2'),value(Date.UTC(2024,1,29)/86400000+25569))
  assert.deepEqual(view(data,{old:true})('B3'),value(0))
  assert.deepEqual(view({...data,'!rows':[{hidden:true}]})('A5'),pending)
  assert.deepEqual(view({...data,'!autofilter':{ref:'A1:A4'}})('A5'),pending)
})
test('unknown syntax, errors, oversized ranges, circular references and external links never become fresh totals',()=>{
  const cells={A1:f('A2'),A2:f('A1'),A3:f('1/0'),A4:f('INDIRECT("B1")'),A5:f('SUM(A1:A4)'),
    B1:f('SUM(A1:XFD1048576)'),B2:f('[1]Other!A1'),B3:f("'[outside.xlsx]tab'!A1"),
    B4:f('DDE("cmd","x")'),B5:f('A1048577'),B6:f('FOO!A1'),B7:f('SUM(A1:A5'),
    B8:f('1+'.repeat(1000)+'1'),B9:f('SUM(B2:B3)'),C1:f('Z2+5'),C2:{...f('1+2'),F:'C2:C4'},Z2:{t:'e',v:42}}
  const read=view(cells)
  for(const name of Object.keys(cells))if(name!=='Z2')assert.deepEqual(read(name),pending,name)
})
