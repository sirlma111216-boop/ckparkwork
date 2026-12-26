'use strict'
const {test}=require('node:test')
const assert=require('node:assert/strict')
const fs=require('node:fs'),vm=require('node:vm')
const self={}
vm.runInNewContext(fs.readFileSync(require.resolve('../public/manual-reader.js'),'utf8'),{self})
const read=wb=>structuredClone(self.ManualReader.read(wb))
const cells=values=>Object.fromEntries(Object.entries(values).map(([k,v])=>[k,
  typeof v==='object'?v:{t:typeof v==='number'?'n':'s',v}]))
function month(label,values,expanded=false){
  const s=cells({A1:label+' 가상 업무',...values})
  for(const [i,c] of [...'ACEGIKM'].entries())s[c+3]={t:'s',v:'일월화수목금토'[i]+(expanded?'요일':'')}
  return s
}
const book=Sheets=>({SheetNames:Object.keys(Sheets),Sheets})
test('compact form reads both overflow columns and keeps original and scheduled dates distinct',()=>{
  const wb=book({sample:month('2037년 12월',{
    E4:1,E5:'□',F5:'  예시 하나  ',
    I32:31,I33:'☑',J33:'[ 1 / 1 ] 예시 둘',
    A41:30,B41:'[12/31] 예시 셋',E41:'□',F41:31,H41:'[1/2] 예시 넷',G41:'☑',
    A48:'기준일',A49:1,B49:'제외할 단계',C49:'☑',E49:'☑',G49:'□',I49:'☑',K49:'□'
  })})
  const snapshot=structuredClone(wb)
  const result=read(wb)
  assert.deepEqual(wb,snapshot)
  assert.deepEqual(result.issues,[])
  assert.deepEqual(result.rows,[
    {sheet:'sample',addr:'E5',raw:'2037-12-01',date:'2037-12-01',title:'예시 하나',checked:false,kind:'task',mark:'□'},
    {sheet:'sample',addr:'I33',raw:'2038-01-01',date:'2037-12-31',title:'예시 둘',checked:true,kind:'task',mark:'☑'},
    {sheet:'sample',addr:'E41',raw:'2037-12-31',date:'2037-12-30',title:'예시 셋',checked:false,kind:'task',mark:'□'},
    {sheet:'sample',addr:'G41',raw:'2038-01-02',date:'2037-12-31',title:'예시 넷',checked:true,kind:'task',mark:'☑'}
  ])
})
test('six-week expanded calendar includes daily rows and later additions, never the divider or payment stages',()=>{
  const wb=book({future:month('2028년 01월',{
    M4:1,M5:'□',N5:'항목 가',C59:31,C69:'☑',D69:'항목 나',
    M71:1,M72:'☑',N72:'예시 루틴',M76:'□',N76:'다섯째',M77:'☑',N77:'구분',
    C171:31,C172:'□',D172:'예시 루틴',C178:'□',D178:'[2/1] 추가',
    A205:'기준일',A206:1,B206:'단계',C206:'☑'
  },true)})
  const {rows,issues}=read(wb)
  assert.deepEqual(issues,[])
  assert.deepEqual(rows.map(r=>r.addr),['M5','C69','M72','M76','C172','C178'])
  assert.equal(rows.filter(r=>r.title==='예시 루틴').length,2)
  assert.ok(rows.every(r=>r.kind==='task'))
  assert.equal(rows.at(-1).raw,'2028-02-01')
  assert.equal(rows.at(-1).date,'2028-01-31')
})
test('leap day and four-week February use the printed calendar year',()=>{
  const {rows,issues}=read(book({
    leap:month('2032년 2월',{A32:29,A33:'☑',B33:'[2/29] 윤일'}),
    normal:month('2037년 2월',{M25:28,M31:'□',N31:'말일',A41:'기준일'})
  }))
  assert.deepEqual(issues,[])
  assert.deepEqual(rows.map(r=>r.raw),['2032-02-29','2037-02-28'])
})
test('annual month labels keep whole titles and exclude supplementary tables',()=>{
  const {rows,issues}=read(book({calendar:cells({
    A1:'2038년 연간 업무',A4:'1월',B4:'☑',C4:'예시 가 · 예시 나 / 예시 다',
    A15:'12월',B15:'□',C15:'예시 라',A24:'1월',B24:'☑',C24:'별도 기록'
  })}))
  assert.deepEqual(issues,[])
  assert.deepEqual(rows.map(r=>[r.addr,r.title,r.checked]),[
    ['B4','예시 가 · 예시 나 / 예시 다',true],['B15','예시 라',false]
  ])
  assert.ok(rows.every(r=>r.date===r.raw&&r.kind==='annual'))
  assert.deepEqual(rows.map(r=>r.date),['2038-01-01','2038-12-01'])
})
test('skip blank, formula, locked, merged, hidden and unsupported checkmarks without dropping safe siblings',()=>{
  const s=month('2032년 2월',{
    A4:1,A5:{t:'s',v:'☑',f:'"☑"'},B5:'수식 1',
    A6:'☑',B6:{t:'s',v:'수식 2',F:'B6:B6'},
    A7:{t:'s',v:'□',s:{protection:{locked:true}}},B7:'잠김',
    A8:'✓',B8:'다른 기호',A9:'☑',B9:'',B10:'표시 없음',
    C4:2,C5:'□',D5:'병합',C6:'☑',D6:'숨김',C7:'□',D7:'허용'
  })
  s['!merges']=[{s:{r:4,c:2},e:{r:4,c:3}}]
  s['!rows']=Array.from({length:6},(_,i)=>({hidden:i===5}))
  const protectedSheet=month('2032년 2월',{A4:1,A5:'☑',B5:'제외'})
  protectedSheet['!protect']={}
  const wb=book({sample:s,protectedSheet,hidden:month('2032년 2월',{A4:1,A5:'☑',B5:'제외'})})
  wb.Workbook={Sheets:[{},{},{Hidden:1}]}
  const {rows,issues}=read(wb)
  assert.deepEqual(rows.map(r=>r.addr),['C7'])
  assert.ok(issues.length)
  assert.ok(!issues.join('').includes('허용'))
})
test('invalid date, incorrect weekday, stale formula and unrelated sheets cannot produce writable addresses',()=>{
  const bad=month('2037년 2월',{
    A4:1,A5:'☑',B5:'[2/29] 잘못된 날짜',A6:'☑',B6:'[2/99] 제목',A7:'☑',B7:'[2/1]',
    C4:3,C5:'☑',D5:'위치 오류',E4:{t:'n',v:3,f:'1+2'},E5:'□',F5:'수식 날짜',
    A41:'기준일',A42:1,B42:'단계',C42:'☑'
  })
  const wrong=month('2037년 2월',{A4:1,A5:'☑',B5:'다른 양식'})
  delete wrong.A3
  for(const wb of [null,{},book({wrong,bad,unrelated:cells({A1:'예시',A4:1,A5:'□',B5:'예시'})})]){
    const {rows,issues}=read(wb)
    assert.deepEqual(rows,[])
    assert.ok(issues.length)
  }
})
