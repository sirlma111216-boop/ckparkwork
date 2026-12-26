'use strict'
// Synthetic cells only. Run from the repository root with node --test tests/forms-settle.cjs
const {test}=require('node:test')
const assert=require('node:assert/strict')
const vm=require('node:vm')
const path=require('node:path')
const fs=require('node:fs')
const drivers={}
const XLSX=require('../public/vendor/xlsx.full.min.js')
vm.runInNewContext(fs.readFileSync(path.join(__dirname,'../public/forms-settle.js'),'utf8'),{self:{FormDrivers:drivers},XLSX})
function sheet(rows,extra={}){
  return {...XLSX.utils.aoa_to_sheet(rows),...extra}
}
function book(sheets){
  return {SheetNames:Object.keys(sheets),Sheets:sheets}
}
function model(code,wb,{sources={},sheet='',changes={}}={}){
  const value=(n,c)=>changes[c]??wb.Sheets[n]?.[c]?.v
  const result=drivers[code]({code,wb,sources,sheet,ym:'2031-04',day:'2031-04-02',value,
    cell:(n,c,type='text',suggest,reason)=>({addr:c,type,value:value(n,c),suggest,reason,locked:!!wb.Sheets[n]?.[c]?.f})})
  const cells=result.sections.flatMap(s=>s.rows.flat().filter(t=>t&&t.addr))
  const stat=label=>result.stats.find(s=>s[0]===label)?.[1]
  return {result,stat,at:addr=>cells.find(c=>c.addr===addr),proposals:cells.filter(c=>c.suggest!==undefined)}
}
const identity='0000000000000'
function pay(){
  return book({
    지급:sheet([['2031년 4월 간병'],['호실','성명','근무일','단가','공제후','신고액','지급액','식별'],
      ['방','테스트',1,100,90,100,90,identity],['총합계',null,null,null,null,null,90]],{
        F3:{t:'n',v:100,f:'C3*D3'},G3:{t:'n',v:90,f:'C3*E3'}
      }),
    근무:sheet([[],['병실','간병료','성명','근무일수'],['방',80,'테스트',2,'DN','DN']])
  })
}
test('care links days and the after-deduction rate, preserves formulas and flags manual totals',()=>{
  const target=pay(),m=model('care',target)
  assert.equal(m.at('C3').suggest,2)
  assert.equal(m.at('D3').suggest,undefined)
  assert.equal(m.at('E3').suggest,80)
  assert.equal(m.stat('차인지급액'),'90')
  const edited=model('care',target,{changes:{C3:2,E3:80}})
  assert.equal(edited.stat('공제액'),'40')
  assert.equal(edited.stat('차인지급액'),'160')
  assert.match(edited.result.issues.join(),/G4/)
  assert.equal(target.Sheets.지급.C3.v,1)
  assert.equal(target.Sheets.지급.F3.f,'C3*D3')
  assert.ok(!JSON.stringify(m.result).includes(identity))
})
test('duplicate names or conflicting daily marks do not silently override days',()=>{
  const t=pay()
  t.Sheets.근무.F3.v='휴'
  assert.equal(model('care',t).at('C3').suggest,undefined)
  t.Sheets.근무.C4={t:'s',v:'테스트'}
  t.Sheets.근무.D4={t:'n',v:4}
  t.Sheets.근무['!ref']='A1:F4'
  assert.equal(model('care',t).proposals.length,0)
})
test('filing suggests one unambiguous matched amount only, excludes a different source month',()=>{
  const filing=book({정산:sheet([[],[],[],['순번','성명','식별','업종','산정액','원천징수액'],[],[1,'테스트',identity]])})
  const src=pay()
  const check=(list,changes={})=>model('care',filing,{sources:{carePay:list},changes})
  assert.equal(check([src]).at('E6').suggest,90)
  assert.equal(check([src,src]).proposals.length,0)
  assert.equal(check([src],{E6:80}).proposals.length,0)
  src.Sheets.지급.A1.v='2031년 3월'
  assert.equal(check([src]).proposals.length,0)
})
const cardNo='DEMO-0000-0000-2222'
const header=['부서명','카드번호','계정과목','사용부서','이용일자','청구금액','가맹점','사용내역']
function card(){
  return book({
    청구:sheet([['카드번호','이용일자','청구금액','가맹점','청구년월'],
      [cardNo,'2031-04-01',30,'상점','2031-04'],[cardNo,'2031-03-05',50,'이전','2031-03']]),
    사용:sheet([header,...[30,30,-30].map(n=>['예시',cardNo,'','','2031-04-01',n,'상점','']),['합계',null,null,null,null,30]],
      {F5:{t:'n',f:'SUM(F2:F4)',v:30}})
  })
}
test('card settlement keeps duplicate occurrences, subtracts refunds once and inspects manual changes',()=>{
  const t=card(),m=model('card',t)
  assert.equal(m.result.sheet,'사용')
  assert.equal(m.stat('거래'),3)
  assert.equal(m.stat('순청구액'),'30')
  assert.equal(m.stat('음수 차감'),'30')
  assert.match(m.result.issues.join(),/중복 후보 2건/)
  assert.match(m.result.notes.join(),/1건 일치/)
  assert.match(m.result.notes.join(),/청구년월이 다른/)
  assert.equal(m.at('F5'),undefined)
  assert.ok(!JSON.stringify(m.result).includes(cardNo))
  const edited=model('card',t,{changes:{F2:31}})
  assert.equal(edited.stat('순청구액'),'31')
  assert.ok(edited.result.sections.some(s=>s.title==='소계 확인'))
})
test('report matching uses distinct date and amount, suggests only into empty cells',()=>{
  const t=card()
  const sources={report:[book({'04.01':sheet([['','사용내역',null,'사용부서','금액'],['','문구',null,'지원',30]])})]}
  assert.equal(model('card',t,{sources}).proposals.length,0)
  const m=model('card',t,{sources,changes:{F3:29}})
  assert.equal(m.at('H2').suggest,'문구')
  assert.equal(m.at('D2').suggest,'지원')
  assert.equal(model('card',t,{sources,changes:{F3:29,H2:'기입'}}).at('H2').suggest,undefined)
})
