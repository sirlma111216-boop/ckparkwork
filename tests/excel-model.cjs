// Run with node --test tests/excel-model.cjs. No DOM, network or workbook files.
'use strict'
const {test}=require('node:test')
const assert=require('node:assert/strict')
const {readFileSync}=require('node:fs')
const {join}=require('node:path')
const vm=require('node:vm')

// The app mixes classic browser scripts and two modules with named exports.
// Load the actual functions in a fresh realm, without copying their logic.
const sources=['data','model','future','excel-model','validate','upgrade'].map(name=>{
  const code=readFileSync(join(__dirname,'..','public',name+'.js'),'utf8')
  return new vm.Script(code.replace(/^export function /gm,'function '),{filename:name+'.js'})
})
function fixture(tasks=[]){
  const context=vm.createContext({today:'2026-12-23',selected:'2026-12-23'})
  for(const source of sources)source.runInContext(context)
  const state={
    start:'2026-01-01',tasks,progress:{},rules:{},edits:{},off:[],work:[],annual:{},
    groups:['공통','병원 외 A','병원','사업장 B'],templates:Array(12).fill(''),guides:[],payments:[]
  }
  const api=vm.runInContext('({setState:value=>db=value,plan:SheetPlan,schedule,stepProgress,upgrade,validState})',context)
  api.setState(state)
  return {...api,state}
}
const clone=x=>JSON.parse(JSON.stringify(x))
const id=n=>'00000000-0000-4000-8000-'+String(n).padStart(12,'0')
function doc(db,n,k,ym='2026-12',g=2,s='ok'){
  db.excel[id(n)]={ym,g,k,at:n,s}
  return id(n)
}
function planned(key='2026-12:2:wages',tasks=[]){
  const api=fixture(tasks)
  const db=api.upgrade(api.state)
  db.xplan[key]=api.plan.defaults(key)
  return {...api,db,key,inspect:()=>api.plan.inspect(key)}
}
const approval=rows=>rows.filter(t=>t.a)
const forMonth=rows=>approval(rows).filter(t=>t.raw==='2027-01-01')

test('old snapshots gain empty maps, preserving prior completions and site exceptions',()=>{
  const {state,validState,upgrade}=fixture([{id:'1-0',title:'급여 입금 확인',g:0,n:1,a:true}])
  state.progress['2026-12-01:1-0']=5
  state.progress['pay:2026-12-01:10']=6
  assert.ok(validState(state))
  const db=upgrade(state)
  assert.ok(validState(db))
  assert.deepEqual(clone([db.excel,db.xplan,db.xmatch]),[{},{},{}])
  assert.equal(db.progress['2026-12-01:1-0'],4)
  assert.equal(db.progress['pay:2026-12-01:10'],4)
  assert.equal(db.tasks.length,3)
  assert.ok(db.edits['2026-12-01:1-0-site1'].deleted)
  assert.ok(db.edits['2026-12-01:1-0-site3'].deleted)
  const once=clone(db)
  assert.deepEqual(clone(upgrade(db)),once)
})

test('workflow 2 backup restores indexes without rerunning workflow migration',()=>{
  const {state,validState,upgrade}=fixture()
  Object.assign(state,{workflow:2,completedOn:{demo:['2026-12-22']},progress:{demo:1}})
  assert.ok(validState(state))
  const db=upgrade(state)
  assert.deepEqual(clone([db.excel,db.xplan,db.xmatch]),[{},{},{}])
  doc(db,1,'payroll')
  const expected=clone(db)
  assert.deepEqual(clone(upgrade(db)),expected)
  assert.ok(validState(expected))
})

test('all material kinds and profile defaults round-trip through validation',()=>{
  const {db,plan,validState}=planned()
  Object.keys(plan.kinds).forEach((k,i)=>{
    const item=db.excel[doc(db,i+1,k)]
    const key=plan.keyFor(item)
    const defaults=plan.defaults(key)
    assert.ok(defaults.needs.includes(k),k)
    db.xplan[key]=defaults
  })
  for(const code of Object.keys(plan.profiles)){
    const key='2026-12:2:'+code
    db.xplan[key]=plan.defaults(key)
  }
  assert.ok(validState(clone(db)))
  assert.deepEqual(clone(plan.defaults('2026-12:1:daily').needs),['ledger'])
  assert.deepEqual(clone(plan.defaults('2026-12:2:daily').needs),['ledger','report'])
})

test('inspection day clamps to the source month, including non-leap and leap February',()=>{
  const {plan}=planned()
  assert.equal(plan.defaults('2027-02:2:wages','2027-03-31').day,'2027-02-28')
  assert.equal(plan.defaults('2028-02:2:wages','2028-03-31').day,'2028-02-29')
  assert.equal(plan.defaults('2028-02:2:wages','2028-01-31').day,'2028-02-01')
  assert.equal(plan.defaults('2028-02:2:wages','2028-02-11').day,'2028-02-11')
  assert.equal(plan.defaults('2028-12:2:wages').due,'2029-01-01')
  assert.equal(plan.defaults('2028-12:2:care').due,'2029-01-10')
  assert.equal(plan.defaults('2028-12:1:fees').due,'2028-12-25')
})

test('the same approval spans the year and its 5/3/2 business-day milestones respect overrides',()=>{
  const {db,schedule}=planned()
  const at=d=>approval(schedule(d))[0]
  const dec=at('2026-12-31')
  assert.equal(dec.key,at('2027-01-01').key)
  assert.equal(dec.raw,'2027-01-01')
  assert.equal(dec.d,'2026-12-31')
  assert.deepEqual(clone(dec.days),['2026-12-23','2026-12-28','2026-12-29','2026-12-31'])
  db.off.push('2026-12-31')
  assert.deepEqual(clone(at('2027-01-01').days),['2026-12-22','2026-12-24','2026-12-28','2026-12-30'])
  db.off=[]
  db.work.push('2027-01-01')
  assert.deepEqual(clone(at('2026-12-01').days),['2026-12-24','2026-12-29','2026-12-30','2027-01-01'])
})

test('a month-end payroll falling on weekend and holiday moves to the previous business day',()=>{
  const {db,key,schedule}=planned('2027-12:1:wages')
  db.off=['2027-12-31']
  const rows=approval(schedule('2028-01-01'))
  assert.equal(rows.length,1)
  assert.equal(rows[0].raw,'2028-01-01')
  assert.equal(rows[0].d,'2027-12-30')
  assert.equal(rows[0].sheetKeys[0],key)
})

test('activation and hiding do not leave ghost reminders or delete prior progress',()=>{
  const {db,key,schedule,stepProgress,validState}=planned()
  const get=()=>schedule('2026-12-23')
  assert.equal(get().length,2)
  const pay=approval(get())[0]
  stepProgress(pay.key,1)
  db.edits[pay.key]={title:'수정한 결재',g:2,raw:pay.raw,a:true}
  db.xplan[key].hidden=true
  assert.equal(get().length,0)
  db.xplan[key].hidden=false
  assert.equal(get().length,2)
  assert.equal(approval(get())[0].p,1)
  assert.equal(approval(get())[0].title,'수정한 결재')
  assert.equal(approval(get())[0].next,'2026-12-28')
  assert.ok(validState(db))
  assert.equal(schedule('2027-07-01').length,0)
})

test('changing an Excel due date after saving a step moves all reminders without losing progress',()=>{
  const {db,key,schedule,stepProgress,validState}=planned()
  const original=approval(schedule('2026-12-23'))[0]
  stepProgress(original.key,1)
  // An older task editor persisted raw even when the user only advanced a step.
  db.edits[original.key]={title:'급여 자료 결재',g:2,raw:original.raw,a:true}
  db.xplan[key].due='2027-01-08'
  const rows=approval(schedule('2027-01-04'))
  assert.equal(rows.length,1)
  const updated=rows[0]
  assert.equal(updated.key,original.key)
  assert.equal(updated.raw,'2027-01-08')
  assert.equal(updated.d,'2027-01-08')
  assert.deepEqual(clone(updated.days),['2026-12-31','2027-01-05','2027-01-06','2027-01-08'])
  assert.equal(updated.p,1)
  assert.equal(updated.next,'2027-01-05')
  assert.deepEqual(clone(db.completedOn[updated.key]),['2026-12-23'])
  assert.ok(validState(db))
  db.xplan[key].due=''
  assert.equal(approval(schedule('2027-01-04')).length,0)
})

test('existing payroll is linked once by site and raw date, independent of other approvals',()=>{
  const {db,key,schedule,plan}=planned('2026-12:2:wages',[
    {id:'other',n:1,g:2,title:'법인카드 결제',a:true},
    {id:'site1',n:1,g:1,title:'급여 입금 확인',a:true},
    {id:'site2',n:1,g:2,title:'급여 입금 확인',a:true}
  ])
  const existing='2027-01-01:site2'
  db.progress[existing]=2
  const before=clone(db)
  const rows=forMonth(schedule('2026-12-23'))
  assert.equal(rows.length,3)
  const attached=rows.filter(t=>t.sheetKeys)
  assert.equal(attached.length,1)
  assert.equal(attached[0].key,existing)
  assert.equal(attached[0].d,'2026-12-31')
  assert.equal(attached[0].p,2)
  assert.match(plan.summary(attached[0]),/미등록/)
  assert.deepEqual(clone(db),before)
  db.xplan[key].hidden=true
  assert.equal(forMonth(schedule('2026-12-23')).length,3)
  assert.ok(forMonth(schedule('2026-12-23')).every(t=>!t.sheetKeys))
  assert.equal(db.progress[existing],2)
})

test('missing and review states are scoped by site and period, and never sign off an approval',()=>{
  const {db,key,schedule,inspect,plan}=planned()
  doc(db,1,'attendance')
  doc(db,2,'transfer','2026-11')
  doc(db,3,'transfer','2026-12',1)
  const payroll=doc(db,4,'payroll','2026-12',2,'review')
  assert.deepEqual(clone(inspect().missing),['transfer'])
  assert.deepEqual(clone(inspect().review),['payroll'])
  doc(db,5,'transfer')
  assert.equal(inspect().ok,false)
  const linked=()=>schedule('2026-12-23').find(x=>x.checkKey===key)
  assert.equal(linked().done,false)
  db.excel[payroll].s='ok'
  assert.equal(inspect().ok,true)
  assert.equal(linked().done,true)
  const pay=approval(schedule('2026-12-23'))[0]
  assert.equal(pay.p,0)
  assert.equal(pay.done,false)
  assert.match(plan.summary(pay),/준비 완료/)
  delete db.excel[payroll]
  assert.equal(linked().done,false)
})

test('a bank statement or cash plus receipt is required, and the needs list is configurable',()=>{
  const {db,key,inspect}=planned('2026-12:2:deposits')
  doc(db,1,'bank')
  assert.equal(inspect().pair,false)
  doc(db,2,'receipt')
  assert.equal(inspect().pair,true)
  assert.deepEqual(clone(inspect().missing),['cash'])
  const link=db.xmatch['2026-12:2']={id:id(3),src:inspect().sources,s:'ok'}
  assert.equal(inspect().ok,false)
  db.xplan[key].needs=['bank','receipt']
  assert.equal(inspect().ok,true)
  link.s='review'
  assert.equal(inspect().ok,false)
  link.s='fail'
  assert.equal(inspect().ok,false)
  delete db.excel[id(1)]
  assert.equal(inspect().pair,false)
  doc(db,4,'cash')
  assert.equal(inspect().pair,true)
  assert.equal(inspect().result,null)
})

test('latest sources determine validity of matches, never a different site or month',()=>{
  for(const kind of ['bank','receipt','cash']){
    const {db,inspect,validState}=planned('2026-12:2:deposits')
    ;['bank','receipt','cash'].forEach((k,i)=>doc(db,i+1,k))
    const previous=inspect()
    db.xmatch[previous.bucket]={id:id(4),src:previous.sources,s:'ok'}
    assert.equal(inspect().ok,true)
    doc(db,5,kind,'2026-12',1)
    doc(db,6,kind,'2027-01')
    assert.equal(inspect().ok,true)
    const next=doc(db,7,kind)
    assert.ok(inspect().sources.includes(next))
    assert.equal(inspect().result,null)
    assert.equal(inspect().ok,false)
    db.xmatch[previous.bucket]={id:id(8),src:inspect().sources,s:'ok'}
    assert.equal(inspect().ok,true)
    delete db.excel[next]
    assert.equal(inspect().result,null)
    assert.equal(inspect().ok,false)
    assert.ok(validState(db))
  }
})

test('the shared index rejects filenames, cell content, untyped metadata and malformed keys',()=>{
  const {db,key,inspect,validState}=planned('2026-12:2:deposits')
  const bank=doc(db,1,'bank')
  doc(db,2,'receipt')
  const {bucket,sources}=inspect()
  db.xmatch[bucket]={id:id(3),src:sources,s:'review'}
  assert.ok(validState(clone(db)))
  for(const [field,k] of [['excel',bank],['xmatch',bucket],['xplan',key]]){
    for(const extra of ['name','path','file','hash','rows','values','amount','diff','warnings']){
      const bad=clone(db)
      bad[field][k][extra]='synthetic-private-field'
      assert.equal(validState(bad),false,field+'.'+extra)
    }
    const invalid=clone(db)
    invalid[field]['synthetic-private.xlsx']=invalid[field][k]
    assert.equal(validState(invalid),false)
  }
  for(const change of [
    d=>d.excel[bank].g=4,
    d=>d.excel[bank].at='yesterday',
    d=>d.excel[bank].s='pending',
    d=>d.excel[bank].k='synthetic.xlsx',
    d=>d.excel[bank].ym='2026-13',
    d=>d.xplan[key].needs=['cash','cash'],
    d=>d.xplan[key].needs=['synthetic.xlsx'],
    d=>d.xplan[key].day='2026-02-29',
    d=>d.xplan[key].due='2027-02-30',
    d=>d.xmatch[bucket].src[0]='synthetic.xlsx',
    d=>d.xmatch[bucket].s='synthetic.xlsx'
  ]){
    const invalid=clone(db)
    change(invalid)
    assert.equal(validState(invalid),false,String(change))
  }
})
