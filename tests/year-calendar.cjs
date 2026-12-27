'use strict'
const {test}=require('node:test')
const assert=require('node:assert/strict')
const fs=require('node:fs')
const path=require('node:path')
const vm=require('node:vm')

const scripts=['data','model','future','app','register','calendar','daily','excel-model'].map(name=>
  new vm.Script(fs.readFileSync(path.join(__dirname,'../public',name+'.js'),'utf8'),{filename:name+'.js'}))
const clone=value=>JSON.parse(JSON.stringify(value))

function fixture(){
  let now=Date.parse('2026-12-29T09:00:00+09:00')
  class Clock extends Date{
    constructor(...args){super(...(args.length?args:[now]))}
    static now(){return now}
  }
  const db={start:'2026-12-01',tasks:[
    {id:'routine',g:2,title:'매일 업무',daily:true},
    {id:'pay',g:2,title:'급여 입금 확인',n:1,a:true,payment:1},
    {id:'retire',g:1,title:'퇴직연금 확인',n:5,a:true},
    {id:'year',g:3,title:'연초 점검',n:4,yearMonth:1}
  ],progress:{},completedOn:{},off:[],work:[],rules:{},edits:{},annual:{},
  templates:Array.from({length:12},(_,i)=>(i+1)+'월 연간 업무'),payments:[{n:1,title:'월초 지급'}],
  excel:{},xplan:{},xmatch:{},groups:['공통','상가','병원','아키디컬']}
  const elements={}
  const node=id=>elements[id]??={classList:{toggle(){}},scrollIntoView(){}}
  const context=vm.createContext({Date:Clock,initial:db,
    document:{getElementById:node,body:{dataset:{}}},window:{scrollTo(){}},
    ExcelDesk:{reminders:()=>'',viewBox:()=>''},ManualSync:{hint:()=>''},ExcelLinks:{dayPanel:()=>''}})
  for(const s of scripts)s.runInContext(context)
  const run=code=>vm.runInContext(code,context)
  run('db=initial;function save(){render()}render()')
  return {db,run,clock:t=>{now=Date.parse(t)},board:()=>node('board').innerHTML,side:()=>node('side').innerHTML}
}

const cell=(html,day)=>html.split('id="month-day-'+day+'"')[1]?.split('</section>')[0]||''

test('ordinary and Excel approvals share one year-end calendar entry per stage',()=>{
  const {db,run,board}=fixture()
  for(const linked of [false,true]){
    if(linked)db.xplan['2026-12:2:wages']=run("SheetPlan.defaults('2026-12:2:wages')")
    run("view=2; go('2026-12-29')")
    const key='2027-01-01:pay'
    assert.deepEqual(clone(run("pool.find(t=>t.key==='2027-01-01:pay').days")),
      ['2026-12-23','2026-12-28','2026-12-29','2026-12-31'])
    for(const [day,label] of [['23','준비 시작'],['28','과장 결재'],['29','이사장 결재'],['31','원래 1/1']]){
      const html=cell(board(),'2026-12-'+day)
      assert.ok(html.includes(label),label)
      assert.equal(html.split('급여 입금 확인').length-1,1)
    }
    run("stepProgress('2027-01-01:pay',3);render()")
    assert.match(cell(board(),'2026-12-29'),/✓ 병원 · 이사장 결재/)
    run('move(1)')
    assert.equal(run('selected'),'2027-01-01')
    assert.equal(run("pool.find(t=>t.key==='2027-01-01:pay').p"),3)
    assert.doesNotMatch(cell(board(),'2027-01-01'),/급여 입금 확인/)
    assert.equal(db.progress[key],3)
  }
})

test('holiday overrides apply to the week, day picker and previous business day',()=>{
  const {db,run,board}=fixture()
  run("page(1)")
  assert.match(board(),/1\/1 \(금\) 신정/)
  db.work.push('2027-01-01')
  db.off.push('2026-12-30')
  run('render()')
  assert.doesNotMatch(board(),/신정/)
  assert.match(board(),/12\/30 \(수\) 휴무/)
  assert.equal(run("pool.find(t=>t.key==='2027-01-01:pay').d"),'2027-01-01')
  run("page(0);go('2027-01-01')")
  assert.match(board(),/2026-12-30 수요일 휴무/)
  assert.doesNotMatch(board(),/신정/)
  assert.equal(run("due(selected).filter(t=>t.type==='매일').length"),1)
})

test('a workstation rolls forward at Seoul midnight and records actual click dates across years',()=>{
  const {clock,run,db}=fixture()
  clock('2026-12-31T14:59:59Z')
  assert.equal(run('rollCalendarDay()'),true)
  run('render()')
  assert.equal(run('selected'),'2026-12-31')
  clock('2026-12-31T15:00:00Z')
  // A click can beat the next clock refresh on a long-running tab.
  run("advance(pool.findIndex(t=>t.key==='2026-12-31:routine'))")
  assert.deepEqual(clone(db.completedOn['2026-12-31:routine']),['2027-01-01'])
  assert.equal(run('rollCalendarDay()'),true)
  run('render()')
  assert.equal(run('today'),'2027-01-01')
  assert.equal(run('selected'),'2027-01-01')
  assert.equal(run('rollCalendarDay()'),false)
  assert.equal(run("due(selected).filter(t=>t.type==='매일').length"),0)
  assert.ok(run("completed(selected).some(t=>t.id==='routine')"))
  run("go('2026-12-29')")
  clock('2027-01-04T09:00:00+09:00')
  run('rollCalendarDay()')
  assert.equal(run('selected'),'2026-12-29')
  run('go(today)')
  assert.equal(run("due(selected).filter(t=>t.type==='매일').length"),1)
  assert.equal(run("due(selected).filter(t=>t.type==='매년').length"),1)
  run('page(6)')
  clock('2027-01-05T09:00:00+09:00')
  run('rollCalendarDay()')
  assert.equal(run('today'),'2027-01-05')
  assert.equal(run('selected'),'2027-01-04')
})

test('annual checklists and batch payment steps have independent year and month keys',()=>{
  const {run,db,side}=fixture()
  run('page(5);ledger.tab(1);ledger.year(11,0,true)')
  assert.equal(db.progress['2026-12-010'],1)
  run('ledger.tab(0);ledger.step(1,0);move(1)')
  assert.equal(run('selected'),'2027-01-01')
  assert.equal(db.progress['pay:2026-12-01:1'],1)
  assert.equal(db.progress['pay:2027-01-01:1'],undefined)
  assert.doesNotMatch(side(),/class="strike"/)
  run('ledger.tab(1);ledger.year(0,0,true)')
  assert.equal(db.progress['2027-01-010'],1)
  assert.equal(db.progress['2026-01-010'],undefined)
  run("go('2028-01-01')")
  assert.doesNotMatch(side(),/class="strike"/)
  assert.equal(run("pool.find(t=>t.key==='2028-01-01:pay').d"),'2027-12-31')
})
