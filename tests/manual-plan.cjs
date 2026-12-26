'use strict'
const {test}=require('node:test')
const assert=require('node:assert/strict')
const fs=require('node:fs'),path=require('node:path'),vm=require('node:vm')
const sandbox={self:{}}
vm.runInNewContext(fs.readFileSync(path.join(__dirname,'../public/manual-plan.js'),'utf8'),sandbox)
const plan=args=>structuredClone(sandbox.self.ManualPlan.plan(args))
const raw='2028-01-01',date='2027-12-31',title='Ａ 병원 입금 확인',sheet='업무일지'
const row=(checked=false,extra={})=>({kind:'task',sheet,addr:'C7',raw,date,title,checked,mark:checked?'☑':'□',...extra})
const task=(p=0,id='base',g=2,extra={})=>({key:'2028-01-01:'+id,id,title:'A병원입금확인',g,raw,d:date,
  steps:['준비','과장','이사장','처리'],p,...extra})
const run=(checked,p,baseline,resolve)=>plan({rows:[row(checked)],tasks:[task(p)],baseline,resolve})
const update=(p,id)=>({key:task(0,id).key,p})
const write=(mark,addr='C7')=>({sheet,addr,raw:mark})

test('첫 연결에서는 완료 우선, 미체크는 중간 단계 보존, 동일한 자료는 변경하지 않음',()=>{
  const first=run(false,2)
  assert.equal(first.matched,1)
  assert.equal(first.partial,1)
  assert.equal(first.skipped,0)
  assert.deepEqual(first.updates,[])
  assert.deepEqual(first.writes,[])
  assert.deepEqual(run(false,2,first.next),first)
  const fromApp=run(false,4)
  assert.deepEqual(fromApp.writes,[write('☑')])
  assert.deepEqual(fromApp.updates,[])
  const fromExcel=run(true,1)
  assert.deepEqual(fromExcel.writes,[])
  assert.deepEqual(fromExcel.updates,[update(4)])
  assert.deepEqual(run(true,4,fromExcel.next),{...fromExcel,updates:[]})
  assert.deepEqual(run(false,4,fromExcel.next).updates,[update(1)])
  assert.deepEqual(run(false,4,fromApp.next).updates,[update(0)])
})

test('직전 단계 복원은 엑셀에서 완료했던 경우에만 적용하고 행 이동에도 유지',()=>{
  const before=run(false,2).next
  const fromExcel=run(true,2,before)
  assert.deepEqual(fromExcel.updates,[update(4)])
  const moved=plan({rows:[row(false,{addr:'K20',sheet:'새 업무일지'})],tasks:[task(4)],baseline:fromExcel.next})
  assert.deepEqual(moved.updates,[update(2)])
  assert.equal(moved.partial,1)
  const fromApp=run(false,4,before)
  assert.deepEqual(fromApp.writes,[write('☑')])
  assert.deepEqual(run(false,4,fromApp.next).updates,[update(0)])
  assert.deepEqual(run(true,3,fromExcel.next).writes,[write('□')])
  assert.deepEqual(run(true,3,fromExcel.next).updates,[])
  const renewed=run(false,4,run(true,3,fromExcel.next).next)
  assert.deepEqual(run(false,4,renewed.next).updates,[update(0)])
})

test('공백과 NFKC만 정규화하며 원래 날짜와 처리일이 모두 맞아야 연결',()=>{
  const same=task()
  for(const change of [{d:raw},{raw:date},{title:'A병원 입금 확인(추가)'},{title:'a병원 입금 확인'}]){
    const result=plan({rows:[row(true)],tasks:[{...same,...change}]})
    assert.equal(result.skipped,1)
    assert.deepEqual(result.updates,[])
  }
  const daily=task(0,'daily',1,{raw:date,type:'매일',steps:['완료']})
  const routine=plan({rows:[row(true,{raw:date})],tasks:[daily]})
  assert.deepEqual(routine.updates,[{key:daily.key,p:1}])
  const badDate='2028-02-31'
  assert.equal(plan({rows:[row(true,{raw:badDate})],tasks:[{...same,raw:badDate}]}).skipped,1)
})

test('사업장 분리 가족은 전원 완료 시에만 체크하고 단계별 진행을 복원',()=>{
  const runFamily=(checked,progress,baseline)=>plan({rows:[row(checked)],baseline,tasks:[
    task(progress[2],'base-site3',3),task(progress[0]),task(progress[1],'base-site1',1)
  ]})
  const initial=runFamily(false,[4,2,0])
  assert.equal(initial.matched,1)
  assert.equal(initial.partial,1)
  assert.deepEqual(initial.writes,[])
  const finished=runFamily(true,[4,2,0],initial.next)
  assert.deepEqual(finished.updates,[update(4,'base-site1'),update(4,'base-site3')])
  assert.equal(finished.partial,0)
  assert.deepEqual(runFamily(false,[4,4,4],finished.next).updates,
    [update(0),update(2,'base-site1'),update(0,'base-site3')])
  const concurrent=runFamily(false,[1,4,4],finished.next)
  assert.deepEqual(concurrent.updates,[update(2,'base-site1'),update(0,'base-site3')])
  assert.equal(concurrent.partial,1)
  const appDone=runFamily(false,[4,4,4],initial.next)
  assert.deepEqual(appDone.writes,[write('☑')])
  const reopened=runFamily(true,[4,3,4],appDone.next)
  assert.deepEqual(reopened.writes,[write('□')])
  assert.equal(reopened.partial,1)
  assert.deepEqual(reopened.updates,[])
})

test('동시 변경이 상충하면 그 행만 보류, 전체 또는 개별 선택 가능',()=>{
  const baseline=run(false,1).next
  const conflict=run(true,2,baseline)
  assert.deepEqual(conflict.updates,[])
  assert.deepEqual(conflict.writes,[])
  assert.deepEqual(conflict.next,baseline)
  const id=conflict.conflicts[0].id
  assert.deepEqual(conflict.conflicts,[{id,sheet,addr:'C7',raw,date,title,checked:true,done:0,total:1,p:2,max:4}])
  const app=run(true,2,baseline,'app')
  assert.deepEqual(app.writes,[write('□')])
  assert.deepEqual(app.updates,[])
  const excel=run(true,2,baseline,{[id]:'excel'})
  assert.deepEqual(excel.updates,[update(4)])
  assert.deepEqual(run(false,4,excel.next).updates,[update(2)])
  const both=run(true,4,baseline)
  assert.deepEqual(both.conflicts,[])
  assert.deepEqual(both.updates,[])
  const undo=run(false,3,both.next)
  assert.deepEqual(undo.conflicts,[])
  assert.deepEqual(undo.updates,[])
  assert.equal(undo.partial,1)
  const independent=plan({rows:[row(true),row(false,{addr:'C8',title:'업무 2'})],
    tasks:[task(2),task(4,'another',1,{title:'업무 2'})],baseline})
  assert.deepEqual(independent.conflicts,conflict.conflicts)
  assert.deepEqual(independent.writes,[write('☑','C8')])
})

test('한 연간 행은 정확히 이어지는 항목만 연결하고 내부 기호는 유지',()=>{
  const parts=['일정','인사·급여','세무','정산/보고'].map((title,i)=>({title,key:raw+i,p:i===1?1:0}))
  const annual=[{raw,parts}],entry=row(true,{kind:'annual',date:raw,title:'인사·급여 · 세무 / 정산/보고'})
  const job=plan({rows:[entry],annual})
  assert.equal(job.matched,1)
  assert.deepEqual(job.updates,[{key:raw+'2',p:1},{key:raw+'3',p:1}])
  const blank={...entry,checked:false,mark:'□'}
  assert.equal(plan({rows:[blank],annual}).partial,1)
  const complete=parts.map(c=>({...c,p:1}))
  assert.deepEqual(plan({rows:[blank],annual:[{raw,parts:complete}]}).writes,[write('☑')])
  assert.deepEqual(plan({rows:[{...entry,title:'세무'}],annual}).updates,[{key:raw+'2',p:1}])
  for(const name of ['급여','일정 · 세무','세무 · 인사·급여','인사·급여 · 세무 / 보고']){
    assert.equal(plan({rows:[{...entry,title:name}],annual}).skipped,1)
  }
  const overlap=plan({rows:[entry,{...entry,title:'세무',addr:'C8'}],annual})
  assert.equal(overlap.skipped,2)
  assert.deepEqual(overlap.updates,[])
})

test('중복된 원본 행·셀·카드, 동명이거나 다른 사업장 가족, 변경된 대상은 자동 반영 금지',()=>{
  for(const tasks of [
    [task(),task()], [task(),task(0,'same',1)], [task(),task(0,'base-site1',3)],
    [task(),task(0,'base-site2',2)], [task(5)], [task(-1)], [task(1,'base',2,{steps:[]})]
  ]){
    const result=plan({rows:[row(true)],tasks})
    assert.equal(result.skipped,1)
    assert.deepEqual(result.updates,[])
  }
  for(const other of [row(false,{title:'다른 업무'}),row(false,{addr:'C9'})]){
    const result=plan({rows:[row(true),other],tasks:[task(),task(4,'other',1,{title:'다른 업무'})]})
    assert.equal(result.skipped,2)
    assert.deepEqual(result.writes,[])
    assert.deepEqual(result.updates,[])
  }
  const baseline=run(false,1).next
  const changed=plan({rows:[row(true)],tasks:[task(0,'new')],baseline})
  assert.equal(changed.skipped,1)
  assert.deepEqual(changed.next,baseline)
})

test('입력 배열과 이전 기준을 수정하지 않으며 재실행 시 추가 쓰기가 없음',()=>{
  const args={rows:[row(true)],tasks:[task(1)],baseline:run(false,1).next}
  const original=structuredClone(args)
  const result=plan(args)
  assert.deepEqual(args,original)
  const stable=run(true,4,JSON.parse(JSON.stringify(result.next)))
  assert.deepEqual(stable.next,result.next)
  assert.deepEqual(stable.updates,[])
  assert.deepEqual(stable.writes,[])
})
