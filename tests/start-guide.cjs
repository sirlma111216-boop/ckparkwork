'use strict'
const test=require('node:test')
const assert=require('node:assert/strict')
const vm=require('node:vm')
const fs=require('node:fs')
const path=require('node:path')
const scripts=['data','model','future','app','daily','flow-next','start-guide'].map(name=>
  new vm.Script(fs.readFileSync(path.join(__dirname,'../public',name+'.js'),'utf8'),{filename:name+'.js'}))

function create(){
  const rows=new Map(),calls=[],cache=new Map()
  const box={isConnected:true},panel={open:true,isConnected:true,parentElement:{}},status={isConnected:true}
  const nodes={'sg-steps':box,'start-guide':panel,'sg-status':status,'xf-open':{click(){calls.push('folder')}}}
  const context=vm.createContext({
    window:{showDirectoryPicker(){},scrollTo(){}},document:{body:{dataset:{}},
      getElementById:id=>id==='xf-browse'?nodes[id]:nodes[id]??={classList:{toggle(){}},scrollIntoView(){}}},
    localStorage:{getItem:k=>cache.get(k),setItem:(k,v)=>cache.set(k,v)},
    MutationObserver:class{observe(){}disconnect(){}},
    setTimeout,ExcelFolder:{state:()=>({name:rows.size?'work':'',permitted:true}),open:async()=>{calls.push('folder');return true},refresh:async()=>{calls.push('refresh');return true}},
    ExcelLinks:{rows,launch(...args){calls.push(args)},dayPanel:()=>''},
    ManualSync:{hint:()=>''},ExcelDesk:{reminders:()=>'',viewBox:()=>''},
    SheetStore:{get:async key=>cache.get(key)}
  })
  const run=code=>vm.runInContext(code,context)
  for(const script of scripts)script.runInContext(context)
  run("groups=['공통','상가','병원','아키디컬'];db.completedOn={};db.start='2026-12-01';db.tasks=[{id:'routine',title:'테스트 일일 루틴',g:2,daily:true}];go('2026-12-29')")
  function add(id,k='ledger',months=['2026-12'],g=2,rootName='work'){
    const item={id,k,g,flowMonths:months,handle:{},checked:true,hash:'current',rootName,path:id+'<b>파일</b>'}
    rows.set(id,item)
    return item
  }
  const guide=run('StartGuide')
  return {run,add,calls,nodes,box,guide,cache,context,panel,status,expand:()=>guide.toggle(panel)}
}

test('first-use guide is visible above routines, connecting stays on the same day',async()=>{
  const {nodes,guide,run,panel,expand,calls}=create()
  const board=nodes.board.innerHTML
  assert.ok(board.includes('테스트 일일 루틴'))
  assert.ok(board.indexOf('테스트 일일 루틴')>board.indexOf('id="start-guide"'))
  assert.ok(board.includes('하루 마감'))
  assert.doesNotMatch(guide.view(),/ open>/)
  expand()
  assert.match(guide.view(),/ open>/)
  panel.open=false
  expand()
  assert.doesNotMatch(guide.view(),/ open>/)
  assert.deepEqual(calls,[])
  await guide.folder()
  assert.equal(run('view'),0)
  assert.deepEqual(calls,['folder'])
  assert.equal(run('selected'),'2026-12-29')
})

test('opening a linked book uses the chosen date, site and directory with last-save feedback only for the same source',async()=>{
  const {add,guide,expand,box,calls,cache,status,run}=create()
  add('old','ledger',['2025-12'])
  const source=add('ledger')
  add('report','report');add('monthly','monthly')
  add('other','report',['2026-12'],2,'elsewhere')
  add('branch','ledger',['2026-12'],1)
  cache.set('flow:status:ledger:2026-12-29',{hash:'current',results:{report:{id:'report',message:'일치 확인'},monthly:{id:'monthly',message:'3칸 반영'}}})
  expand()
  await new Promise(r=>setImmediate(r))
  for(const text of ['경리일보 열기','보고서 열기','월간 내역 열기','결재 보기','12월 마감'])assert.ok(box.innerHTML.includes(text))
  assert.match(status.textContent,/3칸 반영/)
  assert.deepEqual(calls,[])
  await guide.launch();await guide.launch('report');await guide.launch('monthly')
  assert.deepEqual(calls.splice(0),['ledger','report','monthly'].map(id=>[id,true,false,'2026-12-29']))
  source.hash='changed'
  expand()
  await new Promise(r=>setImmediate(r))
  assert.match(status.textContent,/변경/)
  run('group=1')
  expand();guide.launch()
  assert.doesNotMatch(box.innerHTML,/보고서 열기/)
  assert.deepEqual(calls,[[ 'branch',true,false,'2026-12-29' ]])
})

test('duplicate or absent ledgers never launch a guessed file, including across a new year',()=>{
  const {add,guide,expand,box,calls,run}=create()
  add('a');add('b')
  expand();guide.launch()
  assert.match(box.innerHTML,/같은 달 장부가 여러 개/)
  assert.doesNotMatch(box.innerHTML,/<b>파일/)
  assert.deepEqual(calls,[])
  guide.choose('b');guide.launch()
  assert.deepEqual(calls.splice(0),[['b',true,false,'2026-12-29']])
  run("go('2027-01-04')")
  expand();guide.launch()
  assert.match(box.innerHTML,/12월 마감 · 장부 준비/)
  assert.match(box.innerHTML,/PeriodDesk.open\('2026-12'\)/)
  assert.deepEqual(calls,[])
})

test('without a local folder API the guide explains the PC requirement and still offers approval navigation',()=>{
  const {expand,context,box}=create()
  delete context.window.showDirectoryPicker
  expand()
  assert.match(box.innerHTML,/회사 PC의 Chrome 또는 Edge/)
  assert.match(box.innerHTML,/엑셀 자료 보기/)
  assert.match(box.innerHTML,/openApprovalQueue\(\)/)
  assert.doesNotMatch(box.innerHTML,/경리일보 열기/)
})
