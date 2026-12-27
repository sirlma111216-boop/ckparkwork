'use strict'
const {test}=require('node:test')
const assert=require('node:assert/strict')
const fs=require('node:fs'),vm=require('node:vm')
const XLSX=require('../public/vendor/xlsx.full.min.js')
const self={}
vm.runInNewContext(fs.readFileSync(require.resolve('../public/sheet-blocks.js'),'utf8'),{XLSX,self})
const {detect}=self.SheetBlocks
function book(rows,extra={}){
  return {SheetNames:['원본'],Sheets:{원본:{...XLSX.utils.aoa_to_sheet(rows),...extra}}}
}
function groups(wb,kind='other',sections=[],code='workbook'){
  const before=structuredClone(wb)
  const result=detect(wb,{sheet:'원본',sections},code,kind)
  assert.deepEqual(wb,before)
  return structuredClone(result)
}
test('explicit daily groups, including intentionally empty arrays, are authoritative',()=>{
  for(const rowGroups of [[],[{title:'수입',rows:[42]}]])assert.equal(detect(null,{rowGroups}),rowGroups)
})
test('bounded expense entries include empty lines under a relocated SUM, never the footer',()=>{
  for(const last of [6,43,80]){
    const wb=book([[],[],[],['번호','지출일','거래처','내역','금액','계정과목'],[1,45900,'상점','물품',0,'소모품']],{
      '!ref':'A1:F123',['E'+(last+1)]:{t:'n',f:`SUM($E$5:$E$${last})`,v:0}
    })
    const [g]=groups(wb,'monthly')
    assert.equal(g.rows.length,last-4)
    assert.deepEqual(g.rows.slice(-1),[last])
    assert.deepEqual(g.keys,['E'])
    assert.deepEqual(g.inputs,['B','C','D','E','F'])
    assert.equal(g.dateColumn,'B')
  }
})
test('date-paired monthly income separates the two slots and skips undated leftovers',()=>{
  const wb=book([[],[],[],[],['입금일','건강보험',,,,,,,,,,,,'간병'],[,,,,,,,,,'양방',,,'카드'],[,,,,,,,,,'내역','금액'],
    [45900],[],[45901],[],['합계'],[],[]],{'!ref':'A1:N14'})
  const [first,second]=groups(wb,'monthly')
  assert.deepEqual(first.rows,[8,10])
  assert.deepEqual(first.keys,['B','K','M','N'])
  assert.deepEqual(second.rows,[9,11])
  assert.deepEqual(second.keys,['K'])
  assert.deepEqual([first.dateColumn,first.dateOffset,second.dateColumn,second.dateOffset],['A',0,'A',-1])
})
test('room census slots and paired insurance plans follow their own header structure',()=>{
  const rooms=book([[],['일','병실',101,102],[1,'환자수',3,2],[null,'간병',2,1],['합계']])
  const [patients,care]=groups(rooms,'careWork')
  assert.deepEqual(patients.rows,[3])
  assert.deepEqual(care.rows,[4])
  assert.equal(care.dateOffset,-1)
  assert.deepEqual(care.inputs,['C','D'])
  const insurance=book([
    [,, '성명',,, '고용보험','산재보험'],[,, '성명',,, '연간보수총액','연간보수총액'],
    [1,, '직원',,, 12,20],[,, '합계']
  ])
  const [plan]=groups(insurance,'insurance')
  assert.deepEqual(plan.rows,[3])
  assert.deepEqual(plan.inputs,['F','G'])
})
test('adjacent bank settlement grid excludes unrelated columns from the raw statement',()=>{
  const wb=book([
    ['입금일','금액','입금일','입금자명(보호자)','환자명','구분','외래정산','중간정산','중도금','퇴원정산','병원비총계','간병비','총계'],
    [45100,20,45100,'가','나','외래',20]
  ])
  const [grid]=groups(wb,'bank')
  assert.equal(grid.dateColumn,'C')
  assert.deepEqual(grid.keys,['G','H','I','J','L'])
  assert.ok(!grid.inputs.includes('B'))
})
test('real headers separate independent tables, skip formula/merged followers, retain zero entries',()=>{
  const wb=book([
    ['번호','입금일','입금자','입금액','비고'],[1,45100,'자료',0],[2,45100,'자료',5],
    ['합계'],['성명','출근','퇴근'],['직원','08:00','18:00'],['소계'],['설명',1]
  ],{'!merges':[XLSX.utils.decode_range('D2:E2')],D3:{f:'A3*10',t:'n',v:20}})
  const [bank,work]=groups(wb)
  assert.deepEqual(bank.rows,[2])
  assert.deepEqual(bank.inputs,['B','C','D'])
  assert.deepEqual(work.keys,['B','C'])
  assert.deepEqual(work.rows,[6])
})
test('payroll, fees, care, tax, pension and card driver addresses do not leak across sheets or locked fields',()=>{
  const wb=book([['제목']],{'!ref':'A1:AA100',E8:{t:'n',f:'1+1',v:2}})
  const field=(addr,o={})=>({sheet:'원본',addr,type:'number',...o})
  for(const [code,title] of [['payroll','급여 검산'],['fees','점포별 부과 항목'],['care','간병료 지급 검산'],['tax','사업소득'],['pension','가입자별 부담금'],['card','법인카드 사용내역']]){
    const sections=[{title:'셀 목록',rows:[['A1',field('A1')]]},{title,columns:['행','금액','주민세'],rows:[
      [8,field('D8'),field('E8'),field('G8',{locked:true}),field('H8',{sheet:'참고'})],[10,field('D10'),field('E10',{formula:true})]
    ]}]
    const [g]=groups(wb,code,sections,code)
    assert.deepEqual(g.rows,[8,10])
    assert.deepEqual(g.inputs,['D'])
    assert.equal(g.inferred,true)
  }
})
test('unrelated rows, manual checklists, non-editable sheets and large empty formatted regions',()=>{
  assert.deepEqual(groups(book([['결재','과장','이사장'],['업무','완료','월']])),[])
  const wb=book([['일자','내용','금액'],[45100,'입금',1]],{'!ref':'A1:XFD1048576'})
  assert.deepEqual(groups(wb)[0].rows,[2])
  assert.deepEqual(groups(wb,'manual'),[])
  wb.Workbook={Sheets:[{Hidden:1}]}
  assert.deepEqual(groups(wb),[])
  wb.Workbook.Sheets[0].Hidden=0
  wb.Sheets.원본['!protect']={}
  assert.deepEqual(groups(wb),[])
})
