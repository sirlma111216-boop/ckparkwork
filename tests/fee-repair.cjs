'use strict'
// Synthetic files only. Keep link metadata and disk snapshots separate so
// the fixture can model another application replacing a file during a write.
const test=require('node:test')
const assert=require('node:assert/strict')
const fs=require('node:fs')
const vm=require('node:vm')
const {webcrypto,createHash}=require('node:crypto')
const code=fs.readFileSync(require.resolve('../public/fee-repair.js'),'utf8')
const digest=async file=>createHash('sha256').update(new Uint8Array(await file.arrayBuffer())).digest('hex')

async function fixture(){
  const rows=new Map(),disk=new Map(),locks=[],held=[],writes=[],runs=[],open=new Set()
  const dir={
    async isSameEntry(other){return other===this},
    async getFileHandle(name,opts){
      assert.equal(opts.create,false)
      if(!open.has(name))throw Object.assign(Error(),{name:'NotFoundError'})
      return {}
    }
  }
  const swap=async(id,file)=>disk.set(id,{file,hash:await digest(file)})
  for(const [id,k] of [['z','feeTotal'],['a','feeDetail']]){
    const file=new Blob(['before '+k])
    await swap(id,file)
    const handle={id,async isSameEntry(other){return this===other},async queryPermission(opts){
      assert.equal(opts.mode,'readwrite')
      return 'granted'
    }}
    rows.set(id,{id,k,dir,handle,name:k+'.xlsx',hash:disk.get(id).hash,g:1,ym:'2026-11',lastDay:'2026-11-30',refs:['abc']})
  }
  const pair={src:{...rows.get('z')},peer:{...rows.get('a')},repairs:['기간 교정','참조 정리']}
  const plan={labels:[...pair.repairs],total:['fix-total'],detail:['fix-detail']}
  const hooks={}
  function checkLocks(){assert.deepEqual(held,['ckpark-flow-a','ckpark-flow-z'])}
  const ctx={
    crypto:webcrypto,
    navigator:{locks:{async request(key,callback){
      locks.push(key);held.push(key)
      try{return await callback()}finally{assert.equal(held.pop(),key)}
    }}},
    ExcelFolder:{state:()=>({busy:false})},
    ExcelDisk:{async snapshot(handle){checkLocks();return disk.get(handle.id)}},
    ExcelLinks:{rows,indexing:false,async read(id){checkLocks();return {...rows.get(id),...disk.get(id)}},
      async write(id,expected,blob,lastDay,refs){
        checkLocks()
        assert.equal(lastDay,'2026-11-30')
        assert.deepEqual(refs,['abc'])
        const text=await blob.text()
        writes.push(text)
        await hooks.beforeWrite?.(id,text)
        if(expected!==disk.get(id).hash)throw Error('stale disk hash')
        await swap(id,blob)
        const saved=disk.get(id)
        rows.get(id).hash=saved.hash
        await hooks.afterWrite?.(id,text)
        return saved
      }
    },
    SheetStore:{async run(job){
      checkLocks()
      assert.equal(job.action,'fee-repair')
      assert.equal(job.ym,'2026-11')
      assert.equal(job.file,disk.get('z').file)
      assert.equal(job.peer,disk.get('a').file)
      runs.push(job.after?'verify':'plan')
      if(!job.after)return plan
      assert.equal(writes.length,0)
      assert.equal(await job.after[0].text(),plan.total.length?'fix-total':'before feeTotal')
      assert.equal(await job.after[1].text(),plan.detail.length?'fix-detail':'before feeDetail')
      return {ok:hooks.verify!==false}
    }},
    FormExport:{async create(file,{feeFixes}){
      checkLocks()
      assert.equal(file,disk.get(feeFixes===plan.total?'z':'a').file)
      return new Blob(feeFixes)
    }}
  }
  const api=vm.runInNewContext(code+'\nFeeRepair',ctx)
  const apply=()=>api.apply(pair)
  const contents=()=>Promise.all(['z','a'].map(id=>disk.get(id).file.text()))
  return {ctx,apply,contents,pair,plan,open,runs,writes,swap,locks,held,hooks}
}

test('fee repair verifies the entire pair under ordered locks before writing only changed files',async()=>{
  for(const single of [false,true]){
    const f=await fixture()
    if(single)f.plan.total=[]
    await f.apply()
    assert.deepEqual(f.runs,['plan','verify'])
    assert.deepEqual(f.writes,single?['fix-detail']:['fix-total','fix-detail'])
    assert.deepEqual(await f.contents(),[single?'before feeTotal':'fix-total','fix-detail'])
    assert.deepEqual(f.locks,['ckpark-flow-a','ckpark-flow-z'])
    assert.deepEqual(f.held,[])
  }
})
test('locked, read-only, replaced, stale or mismatched fee inputs stop before preparing a correction',async()=>{
  for(const [change,message] of [
    [f=>f.open.add('~$feeTotal.xlsx'),/열려/],
    [f=>f.open.add('~$feeDetail.xlsx'),/열려/],
    [f=>f.pair.peer.handle.queryPermission=async()=>'denied',/권한/],
    [f=>f.swap('a',new Blob(['external'])),/바뀌/],
    [f=>f.ctx.ExcelLinks.rows.get('z').handle={...f.pair.src.handle},/바뀌/],
    [f=>f.pair.peer.dir={},/바뀌/],
    [f=>f.pair.peer.ym='2026-12',/바뀌/],
    [f=>f.pair.peer.handle=f.pair.src.handle,/바뀌/],
    [f=>f.ctx.ExcelLinks.indexing=true,/바뀌/]
  ]){
    const f=await fixture()
    await change(f)
    await assert.rejects(f.apply(),message)
    assert.deepEqual(f.runs,[])
    assert.deepEqual(f.writes,[])
    assert.deepEqual(f.held,[])
  }
})
test('an altered preview or a failed cell comparison leaves both workbooks intact',async()=>{
  const f=await fixture()
  f.pair.repairs.pop()
  await assert.rejects(f.apply(),/바뀌/)
  assert.deepEqual(f.runs,['plan'])
  f.pair.repairs=[...f.plan.labels]
  f.hooks.verify=false
  await assert.rejects(f.apply(),/셀 대조/)
  assert.deepEqual(f.runs,['plan','plan','verify'])
  assert.deepEqual(f.writes,[])
  assert.deepEqual(await f.contents(),['before feeTotal','before feeDetail'])
})
test('second-file failure rolls back prior writes, even if the second write already reached disk',async()=>{
  for(const phase of ['beforeWrite','afterWrite']){
    const f=await fixture()
    f.hooks[phase]=async(id,text)=>{if(text==='fix-detail')throw Error('fixture failure')}
    await assert.rejects(f.apply(),/fixture failure/)
    assert.deepEqual(f.writes,['fix-total','fix-detail',...(phase==='afterWrite'?['before feeDetail']:[]),'before feeTotal'])
    assert.deepEqual(await f.contents(),['before feeTotal','before feeDetail'])
    assert.deepEqual(f.held,[])
  }
})
test('concurrent external edits survive failure and rollback regardless of which file changed',async()=>{
  for(const id of ['z','a']){
    const f=await fixture()
    f.hooks.afterWrite=async(_,text)=>{
      if(text==='fix-detail')await f.swap(id,new Blob(['external']))
    }
    await assert.rejects(f.apply(),/복원.*백업/)
    assert.deepEqual(await f.contents(),id==='z'?['external','before feeDetail']:['before feeTotal','external'])
    assert.deepEqual(f.writes,['fix-total','fix-detail',id==='z'?'before feeDetail':'before feeTotal'])
    assert.deepEqual(f.held,[])
  }
})
test('a concurrent edit to the detail file between writes is preserved and the summary is restored',async()=>{
  const f=await fixture()
  f.hooks.afterWrite=async(_,text)=>{
    if(text==='fix-total')await f.swap('a',new Blob(['new detail']))
  }
  await assert.rejects(f.apply(),/복원|바뀌/)
  assert.deepEqual(await f.contents(),['before feeTotal','new detail'])
  assert.equal(f.writes.at(-1),'before feeTotal')
  assert.deepEqual(f.held,[])
})
