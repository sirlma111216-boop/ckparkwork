const test=require('node:test')
const assert=require('node:assert/strict')
global.self=global
global.XLSX=require('../public/vendor/xlsx.full.min.js')
require('../public/sheet-blocks.js')
require('../public/blocks-register.js')

function detect(rows,kind='other',attrs={}){
  const sheet='서식',ws=Object.assign(XLSX.utils.aoa_to_sheet(rows,{sheetStubs:true}),attrs)
  return SheetBlocks.detect({SheetNames:[sheet],Sheets:{[sheet]:ws}},{sheet},'workbook',kind)
}
const blank=n=>Array(n).fill(null)
test('문서 대장 · 빈 서식과 반복 머리글, 숨긴 열, 하단 문구 구분',()=>{
  const header=['No','접수 일자','발신처','제목','담당부서','담당자']
  const groups=detect([header,[1,'','','예시','',''],blank(6),header,blank(6),['※ 안내',...blank(5)]],
    'other',{'!cols':[,,,,{hidden:true}]})
  assert.deepEqual(groups[0].rows,[2,3,5])
  assert.deepEqual(groups[0].inputs,['B','D'])
})
test('발급대장 · 결재란, 발급번호, 이름 제외',()=>{
  const [g]=detect([['NO','발행번호','발급일','소속','이름','확인','결재','','','비고'],
    [...blank(6),'담당',...blank(3)],[1,...blank(9)]])
  assert.deepEqual(g.rows,[3])
  assert.deepEqual(g.inputs,['C','D','J'])
})
test('수령대장 · 성명, 서명란 아래 안내행 제외',()=>{
  const [g]=detect([['NO','성명','수령확인','비고'],[1,'예시',null,null],[null,null,null,'안내']],'payroll')
  assert.deepEqual(g.rows,[2])
  assert.deepEqual(g.inputs,['C','D'])
})
test('합계가 앞에 있는 기부금 명세 · 기존 셀만 사용하고 수식·숨김·합계 제외',()=>{
  const groups=detect([['기부자',...blank(5),'유형코드','건수','금액'],[],[],[...blank(4),'합계'],
    blank(9),blank(9),[...blank(7),{t:'n',f:'1+2',v:3},null],[],blank(9)],
    'payroll',{'!rows':[,,,,,{hidden:true}]})
  assert.deepEqual(groups.map(g=>[g.rows,g.inputs]),[[[5],['H','I']],[[7],['I']]])
})
test('의료비 · 주민번호, 사업자번호 제외',()=>{
  const [g]=detect([[...blank(7),'지급내역'],[...blank(6),'의료증빙코드','건수','금액'],
    [],[...blank(4),'합계'],blank(9)],'payroll')
  assert.deepEqual(g.inputs,['H','I'])
  assert.deepEqual(g.rows,[5])
})
test('매출 및 매입 · 날짜 한 열, 두 열 형식 구분',()=>{
  for(const [date,cols,item] of [[['작성일자'],['E','F','G'],'사용과목'],[['월','일'],['F','G','H'],'매출과목']]){
    const [g]=detect([[...date,...blank(3),'매수','공급가액','부가세',item],['합계'],blank(9),['소계',...blank(8)]],'sales')
    assert.deepEqual(g.inputs,cols)
    assert.deepEqual(g.rows,[3])
  }
})
test('출퇴근 · 좌우 일자열 구분, 집계 제외',()=>{
  const gs=detect([0,1,2,3].map(i=>[45000+i,'월','09:00','18:00',null,null,45030+i,'화',null,null])
    .concat([['합계',...blank(9)]]),'attendance')
  assert.deepEqual(gs.map(g=>[g.dateColumn,g.inputs,g.rows]),[['A',['C','D'],[1,2,3,4]],['G',['I','J'],[1,2,3,4]]])
})
test('머리글만 있는 경우 · 가상의 입력행을 만들지 않음',()=>{
  assert.deepEqual(detect([['성명','근무지우편번호','비고']],'payroll'),[])
})
test('부서 근태 · 같은 행의 시각 쌍과 기호를 구분',()=>{
  const dates=Array.from('월화수목금토일',(d,i)=>[i+1,d,0.35,0.75,'●','08:00','16:00','■'])
  const groups=detect([[null,null,'예시',null,null,'예시'],...dates],'attendance')
  assert.deepEqual(groups.map(g=>g.timeColumns),[['C','D'],['F','G']])
  assert.deepEqual(groups[0].rows,[2,3,4,5,6,7,8])
  assert.equal(groups[0].dateColumn,'A')
  assert.deepEqual(detect(dates,'attendance'),[])
})
test('근태 내보내기 · 표 끝의 머리글과 계산 열 제외',()=>{
  const [g]=detect([[...blank(7),45000,0.4,0.7,0.3],[...blank(7),'출근일자','출근시간','퇴근시간','합계']],'attendance')
  assert.deepEqual(g.rows,[1])
  assert.deepEqual(g.timeColumns,['I','J'])
})
test('근무표 · 휴일이 병기된 날짜 아래의 배정 칸',()=>{
  const rows=[Array.from('일월화수목금토')]
  for(let i=0;i<4;i++)rows.push(Array.from({length:7},(_,j)=>7*i+j+1),blank(7))
  rows[1][0]='1(휴일)'
  const gs=detect(rows,'attendance')
  assert.equal(gs.length,7)
  assert.deepEqual(gs[0].rows,[3,5,7,9])
  assert.equal(gs[0].dateOffset,-1)
})
