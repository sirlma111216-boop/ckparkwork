'use strict'
const test=require('node:test')
const assert=require('node:assert/strict')
const vm=require('node:vm')
const fs=require('node:fs')
const path=require('node:path')
const code=fs.readFileSync(path.join(__dirname,'../public/day-close.js'),'utf8')
const day='2026-12-29',ym='2026-12'
function fixture(){
  const nodes={},rows=new Map(),store=new Map(),books={},actions=[]
  const $=id=>nodes[id]??={
    isConnected:true,open:false,showModal(){this.open=true},close(){this.open=false},replaceChildren(){},
    getAttribute(k){return this[k]??null},setAttribute(k,v){this[k]=v},removeAttribute(k){delete this[k]},
    addEventListener(name,fn){this[name+'Action']=fn},
    querySelectorAll(q){
      const key=q==='[data-book]'?'book':'task'
      this.buttons=[...this.innerHTML.matchAll(new RegExp('data-'+key+'="([^"]+)"','g'))].map(m=>({dataset:{[key]:m[1]}}))
      return this.buttons
    }
  }
  const ctx={window:{},$,view:0,document:{body:{classList:{add(){},remove(){}}}},selected:day,today:day,
    groups:['공통','상가','병원','아키디컬'],group:2,pool:[],items:[],db:{completedOn:{},start:'2026-12-01'},
    md:d=>d.slice(5),esc:s=>String(s).replaceAll('<','&lt;').replaceAll('>','&gt;'),
    queue:(d,source)=>source.filter(t=>!t.done&&t.next<=d&&(t.type!=='매일'||t.d===d)&&
      Date.parse(t.d)>=Date.parse(d)-31*86400000&&(!t.n||t.d>=ctx.db.start||t.p)),
    openApprovalQueue:()=>actions.push(['approvals']),page:i=>actions.push(['page',i]),
    edit:i=>{$('modal').showModal();actions.push(['edit',i])},
    NextBooks:{belongs:(r,m)=>r.flowMonths.includes(m)},DayRelations:{audit:async()=>[]},
    ExcelLinks:{rows,read:async id=>rows.get(id),refresh(){},launch:(...args)=>actions.push(args)},
    SheetStore:{get:async id=>store.get(id),commit:async pairs=>pairs.forEach(([k,v])=>store.set(k,v)),
      run:async job=>{assert.equal(job.action,'period');return books[job.g===2?job.kind:job.g]}}}
  vm.runInNewContext(code,ctx)
  const open=()=>ctx.window.DayClose.open()
  function linked(){
    for(const g of [1,3]){
      const id='branch'+g
      rows.set(id,{id,k:'ledger',g,hash:id,file:{},handle:{},checked:true,rootName:'work',flowMonths:[ym]})
      books[g]=[{date:ym,issues:[],day:{date:day,income:10*g,expense:5,opening:700,closing:695+10*g,accounts:[{}],count:2},
        monthCheck:{income:10*g,expense:5,matched:true}}]
    }
    for(const k of ['ledger','report','monthly']){
      rows.set(k,{id:k,k,hash:k+'1',file:{},handle:{},checked:true,g:2,rootName:'work',flowMonths:[ym],lastDay:day,lastEdit:1})
      const rec={date:day,income:120,expense:40,issues:[]}
      books[k]=k==='monthly'?[{date:ym,issues:[],days:[rec]}]:[{...rec,opening:500,closing:580}]
    }
    const status={hash:'ledger1',pending:false,issues:[],results:{
      report:{id:'report',message:'일치 확인',issues:[]},monthly:{id:'monthly',count:2,issues:[]}}}
    store.set('flow:status:ledger:'+day,status)
    store.set('flow:history:monthly:'+day,{hash:'monthly1',sourceId:'ledger'})
    return status
  }
  return {ctx,actions,rows,store,books,open,linked,$,nodes}
}
const task=(title,d,days=[d],p=0,type='매월')=>({title,key:title,g:1,type,d,days,p,done:p===days.length,
  steps:days.length>1?['작성','과장 결재','이사장 결재','처리']:['완료'],a:days.length>1,next:days[p]||d,n:type==='매월'?1:undefined})

test('the entire pool is checked, counting only due stages and leaving later approvals separate',async()=>{
  const {ctx,actions,open,linked,$}=fixture()
  linked()
  const end='2026-12-31',steps=['2026-12-23','2026-12-28',day,end]
  ctx.pool.push(task('루틴',day,[day],0,'매일'),task('급여',end,steps,1),task('향후 처리',end,steps,3),
    task('지난 건','2026-12-28'),task('어제 루틴','2026-12-28',['2026-12-28'],0,'매일'),task('처리한 건',day,[day],1),task('미래 업무','2027-01-20'),task('시작 전','2026-11-01'),task('오래된 개별 업무','2026-10-05',[],0,'추가'))
  await open()
  assert.match($('dc-state').textContent,/확인 필요 · 미처리 업무 3건 · 남은 단계 4개 · 확인할 장부 0개/)
  const panel=$('dc-tasks')
  for(const name of ['루틴','급여','과장 결재','향후 처리','다음 단계 예정','지난 건','처리한 건','선택일에 할 단계 <b>1건 · 남은 단계 1개','최근 31일 <b>2건 · 남은 단계 2개','앞 단계부터 진행'])assert.ok(panel.innerHTML.includes(name))
  assert.doesNotMatch(panel.innerHTML,/미래 업무|시작 전|어제 루틴|오래된 개별 업무/)
  panel.buttons.find(b=>b.dataset.task==='1').onclick()
  assert.deepEqual(actions,[['edit',1]])
  assert.equal($('writer').open,false)
  assert.equal(ctx.pool[1].p,1)
  $('modal').close();$('modal').closeAction()
  await new Promise(r=>setImmediate(r))
  assert.equal($('writer').open,true)
})
test('five primary books cover three sites with local summary only and date-preserving navigation',async()=>{
  const {actions,store,open,linked,$}=fixture()
  linked()
  $('writer').setAttribute('aria-label','엑셀 양식')
  await open()
  assert.match($('writer').getAttribute('aria-label'),/하루 마감 점검/)
  assert.match($('dc-state').textContent,/하루 점검 완료/)
  assert.match($('dc-books').innerHTML,/마감 잔액 580원/)
  assert.match($('dc-books').innerHTML,/2칸 자동 반영 기록 확인/)
  await $('dc-save').onclick()
  const result=store.get('flow:day:'+day)
  assert.ok(result.flow)
  assert.deepEqual(Object.keys(result).sort(),['at','flow','summary'])
  $('dc-books').buttons.find(b=>b.dataset.book==='report').onclick()
  assert.deepEqual(actions,[['report',true,false,day]])
  assert.equal($('writer').getAttribute('aria-label'),'엑셀 양식')
})
test('site summaries expose missing evidence, then surface the affected business and actual issue',async()=>{
  const {ctx,open,linked,$,books,rows}=fixture()
  linked()
  ctx.DayRelations.audit=async(day,base)=>{
    base.find(b=>b.g===1).external=false
    return []
  }
  await open()
  assert.match($('dc-state').textContent,/증빙 확인 필요.*통장·수납 미확인 상가/)
  assert.match($('dc-sites').innerHTML,/병원.*상가.*아키디컬/s)
  assert.match($('dc-sites').innerHTML,/순증감 \+25원/)
  books[1][0].day.issues=['월간 합계 불일치']
  rows.delete('branch3')
  await $('dc-refresh').onclick()
  assert.match($('dc-state').textContent,/확인할 장부 2개/)
  assert.match($('dc-books').innerHTML,/상가<span>확인 필요 1건.*월간 합계 불일치.*아키디컬<span>확인 필요 1건/s)
})
test('missing links, duplicate ledgers, absent evidence and stale histories cannot mark the day complete',async()=>{
  const {open,linked,$,rows,store}=fixture()
  await open()
  assert.match($('dc-state').textContent,/확인할 장부 5개/)
  const status=linked()
  rows.set('second',{...rows.get('ledger'),id:'second'})
  await $('dc-refresh').onclick()
  assert.match($('dc-books').innerHTML,/여러 개/)
  rows.delete('second')
  store.delete('flow:history:monthly:'+day)
  await $('dc-refresh').onclick()
  assert.match($('dc-state').textContent,/확인할 장부 1개/)
  status.hash='old'
  await $('dc-refresh').onclick()
  assert.match($('dc-state').textContent,/확인할 장부 3개/)
  store.clear()
  await $('dc-refresh').onclick()
  assert.match($('dc-books').innerHTML,/PC 저장 기록 미확인/)
  assert.doesNotMatch($('dc-state').textContent,/하루 점검 완료/)
})
test('day totals are independently compared and other dates never stand in for a missing row',async()=>{
  const {open,linked,$,books}=fixture()
  linked()
  books.report[0].income-=25
  books.monthly[0].days[0].date='2026-12-30'
  await open()
  assert.match($('dc-books').innerHTML,/수입 차이 25원/)
  assert.match($('dc-books').innerHTML,/해당 날짜의 수입·지출/)
  assert.match($('dc-state').textContent,/확인할 장부 2개/)
})
test('recheck a saved day after another day is added, still detect edits to that day',async()=>{
  const {open,linked,$,rows,books}=fixture()
  linked()
  for(const [k,records] of Object.entries(books))records[0].dayStamp='day-'+k
  await open()
  await $('dc-save').onclick()
  for(const row of rows.values()){
    row.hash+='later'
    row.lastDay='2026-12-30'
  }
  await $('dc-refresh').onclick()
  assert.match($('dc-state').textContent,/하루 점검 완료/)
  books.monthly[0].dayStamp+='changed'
  await $('dc-refresh').onclick()
  assert.match($('dc-state').textContent,/확인할 장부 1개/)
  books.ledger[0].dayStamp+='changed'
  await $('dc-refresh').onclick()
  assert.match($('dc-state').textContent,/확인할 장부 3개/)
})
test('a future date stays a preview even with matching files and no open tasks',async()=>{
  const {open,linked,$,ctx}=fixture()
  linked()
  ctx.today='2026-12-28'
  await open()
  assert.match($('dc-state').textContent,/예정일 미리보기/)
  assert.equal($('dc-save').disabled,true)
})
