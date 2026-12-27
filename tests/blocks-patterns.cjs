'use strict'
const test=require('node:test')
const assert=require('node:assert/strict')
global.self=global
global.XLSX=require('../public/vendor/xlsx.full.min.js')
for(const file of ['manual-reader','sheet-blocks','sheet-items','blocks-patterns'])require('../public/'+file+'.js')
function analyze(rows,attrs={},kind='other'){
  const ws=Object.assign(XLSX.utils.aoa_to_sheet(rows),attrs)
  const wb={Sheets:{원본:ws},SheetNames:['원본']},model={sheet:'원본',paper:{hiddenRows:[]}}
  const before=JSON.stringify(wb)
  const groups=SheetBlocks.detect(wb,model,'workbook',kind)
  SheetItems.prepare(wb,model,[],groups)
  assert.equal(JSON.stringify(wb),before)
  assert.deepEqual(model.rowVisibility,[])
  return model.paper.groups
}
test('duplicated headings, totals and calculated balances leave only the source columns',()=>{
  const [list]=analyze([['과목','차변','대변','과목'],['입력',34,1],['합계',34,1],['제외',32,1]])
  assert.equal(list.method,'layout')
  assert.deepEqual(list.items.map(x=>x.r),[2])
  assert.deepEqual(list.keys,['B','C'])
})
test('separate empty import templates from XLS exports without any records',()=>{
  const headings=['거래처코드','매출카드사[20]','카드(가맹점)번호[15]','수수료[5]']
  const [index]=analyze([headings])
  assert.equal(index.readOnly,true)
  assert.equal(index.method,'columns')
  const z={t:'z'}
  const [list]=analyze([headings],{'!ref':'A1:D6',B2:z,C2:z,D2:z,B3:z,C3:z,D3:z,B4:z,D4:{t:'n',v:10,f:'SUM(D2:D3)'},'!rows':[,,{hidden:true}]})
  assert.equal(list.method,'layout')
  assert.deepEqual(list.items.map(x=>x.r),[2])
  assert.deepEqual(list.inputs,['B','D'])
  assert.equal(list.items[0].blank,true)
})
test('series ignore hidden rows, sensitive columns and formulas',()=>{
  const [list]=analyze([['목록','계좌번호','기록'],['대상1',12,1],['대상2',13,2],['대상3',14,3],['대상4',15,4]],{
    '!rows':[,,{hidden:true}],C5:{t:'n',v:4,f:'SUM(C2:C4)'}
  })
  assert.equal(list.method,'index')
  assert.equal(list.readOnly,true)
  assert.deepEqual(list.keys,['C'])
  assert.deepEqual(list.items.map(x=>x.r),[2,4])
})
test('XLS with headings but no physical input cells falls back to existing content',()=>{
  const ws=XLSX.utils.aoa_to_sheet([['거래일','내역','금액']])
  ws['!ref']='A1:C4'
  const model={sheet:'원본',paper:{hiddenRows:[]}}
  const groups=[{inferred:true,title:'거래',role:'detail',inputs:['A','B','C'],keys:['C'],rows:[2,3,4]}]
  SheetItems.prepare({Sheets:{원본:ws}},model,[],groups,true)
  const [list]=model.paper.groups
  assert.ok(list.readOnly)
  assert.equal(list.method,'columns')
  assert.deepEqual(list.items.map(x=>x.col+x.r),['A1','B1','C1'])
  assert.deepEqual(model.rowVisibility,[])
})
test('outlines remain navigable without treating notes, formulas or hidden content as entries',()=>{
  const [list]=analyze([['업무 안내'],['숨긴 행'],['참고 사항']],{'!rows':[,{hidden:true}]})
  assert.equal(list.readOnly,true)
  assert.deepEqual(list.items.map(x=>x.label),['업무 안내','참고 사항'])
  assert.deepEqual(list.inputs,[])
  assert.deepEqual(analyze([['목차']],{'!protect':{}}),[])
  assert.deepEqual(analyze([]),[])
})
test('handover calendar points to its real checkboxes with original completion states',()=>{
  const rows=[['2037년 12월 가상 업무'],[],['일','','월','','화','','수','','목','','금','','토'],[,,,,1],[,,,,'□','예시 하나'],[,,,,'☑','예시 둘']]
  const [list]=analyze(rows,{},'manual')
  assert.equal(list.role,'checklist')
  assert.equal(list.count,1)
  assert.deepEqual(list.items.map(x=>x.col+x.r),['E5','E6'])
})
test('duplicate amount columns honor percentage headers, totals and measurement units',()=>{
  const [amounts]=analyze([['과목'],['','금액','','비율(%)','금액','','비율(%)'],['자료',10,0,25,20,0,50],['합계',10,0,25,20,0,50]])
  assert.deepEqual(amounts.keys,['B','E'])
  assert.deepEqual(amounts.items.map(i=>i.r),[3])
  const [repairs]=analyze([['공사 내역'],[],[],['','금액(노무비+재료비+경비)','비고'],['시공',20],['소계',20]])
  assert.equal(repairs.method,'layout')
  assert.deepEqual(repairs.items.map(i=>i.r),[5])
})
test('time card serials and holidays remain legible and point at input rows',()=>{
  require('../public/blocks-register.js')
  const dates=Array.from('월화수목금토일',(d,i)=>[i+1,d,0.375,0.75,'●'])
  const [hours]=analyze([[null,null,'가상 직원'],...dates],{},'attendance')
  assert.equal(hours.items[0].label,'09:00 · 18:00')
  const calendar=[Array.from('일월화수목금토')]
  for(let i=0;i<4;i++)calendar.push(Array.from({length:7},(_,j)=>7*i+j+1),Array(7).fill('배정'))
  calendar[1][0]='1(휴일)'
  const [week]=analyze(calendar,{},'attendance')
  assert.equal(week.items[0].day,'01일')
  assert.equal(week.items[0].r,3)
})
