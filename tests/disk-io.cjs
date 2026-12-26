// node --test tests/disk-io.cjs. Set CKPARK_OPFS_TESTS=1 to include headless Edge.
'use strict'
const test=require('node:test')
const assert=require('node:assert/strict')
const fs=require('node:fs'),path=require('node:path'),vm=require('node:vm')
const XLSX=require('../public/vendor/xlsx.full.min.js')
const code=fs.readFileSync(path.join(__dirname,'../public/excel-disk.js'),'utf8')
function sample(n,type='xlsx'){
  const wb=XLSX.utils.book_new()
  XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet([['검증용',n]]),'Sheet1')
  return new Blob([XLSX.write(wb,{type:'array',bookType:type})],{type:'application/octet-stream'})
}
const missing=()=>new DOMException('missing','NotFoundError')
function fixture(type='xlsx'){
  const state={value:sample(1,type),permission:'granted',opens:0,aborts:0,closes:0}
  const data=new Map()
  const indexedDB={open(){
    const req={result:{
      transaction(){
        const tx={objectStore:()=>({
          get(id){
            const q={result:data.get(id)}
            queueMicrotask(()=>q.onsuccess())
            return q
          },
          put(value,id){if(!state.full)data.set(id,value)},
          delete(id){data.delete(id)},
          clear(){data.clear()}
        })}
        setImmediate(()=>state.full?tx.onabort():tx.oncomplete())
        return tx
      }
    }}
    queueMicrotask(()=>req.onsuccess())
    return req
  }}
  const locks=new Map()
  const navigator={locks:{request(name,{mode},fn){
    assert.equal(mode,'exclusive')
    const current=Promise.resolve(locks.get(name)).then(fn,fn)
    locks.set(name,current)
    return current
  }}}
  const scope=vm.createContext({File,Blob,crypto,indexedDB,navigator,TextEncoder})
  const disk=vm.runInContext(code+'\nExcelDisk',scope)
  const handle={
    name:'시험.'+type,
    queryPermission:async()=>state.permission,
    getFile:async()=>{
      if(state.deleted)throw missing()
      return new File([state.value],handle.name,{lastModified:1000,type:state.value.type})
    },
    isSameEntry:async e=>e===handle,
    createWritable:async options=>{
      assert.equal(options.mode,'exclusive')
      state.opens++
      if(state.osLock)throw new DOMException('locked','NoModificationAllowedError')
      let pending
      return {
        async write(blob){
          pending=blob
          state.onWrite?.()
        },
        async close(){
          if(state.failClose)throw new DOMException('failure','AbortError')
          state.closes++
          state.value=state.replaced||pending
        },
        async abort(){state.aborts++}
      }
    }
  }
  const dir={
    queryPermission:async()=>state.permission,
    getFileHandle:async(name,options)=>{
      assert.equal(options.create,false)
      if(name===handle.name&&!state.deleted)return state.moved?{}:handle
      if(name==='~$'+handle.name&&state.lock)return {}
      throw missing()
    }
  }
  const snapshot=()=>disk.snapshot(handle)
  const write=(expected,n)=>disk.write({handle,dir,id:'one',expected,blob:typeof n==='number'?sample(n,type):n})
  return {disk,state,handle,snapshot,write}
}
for(const type of ['xls','xlsx','xlsm'])test(type+' · snapshots are detached, retain first and latest unique pre-write copies',async()=>{
  const {disk,handle,snapshot,write,state}=fixture(type)
  const initial=await snapshot()
  assert.equal(initial.file.name,handle.name)
  assert.equal(initial.file.lastModified,1000)
  assert.equal(initial.file.type,state.value.type)
  assert.match(initial.hash,/^[0-9a-f]{64}$/)
  assert.equal((await write(initial.hash,state.value)).hash,initial.hash)
  assert.equal(state.opens,0)
  const next=await write(initial.hash,2)
  assert.equal((await disk.backups('one')).length,1)
  assert.equal((await snapshot()).hash,next.hash)
  const third=await write(next.hash,3)
  await write(third.hash,4)
  const list=await disk.backups('one')
  assert.deepEqual(Array.from(list,item=>item.hash),[third.hash,initial.hash])
  assert.ok(list[1].original)
  const wb=XLSX.read(await list[1].file.arrayBuffer(),{type:'array'})
  assert.equal(wb.Sheets.Sheet1.B1.v,1)
  await disk.forget('one')
  assert.equal((await disk.backups('one')).length,0)
  await write((await snapshot()).hash,5)
  await disk.clear()
  assert.equal((await disk.backups('one')).length,0)
})

test('unavailable permission, storage, moved/deleted file or a lock stops saving',async()=>{
  for(const [key,val,reason] of [
    ['permission','prompt','permission'],['permission','denied','permission'],
    ['deleted',true,'missing'],['moved',true,'missing'],['lock',true,'locked'],
    ['osLock',true,'locked'],['full',true,'storage'],['failClose',true,'write']
  ]){
    const {write,state,snapshot}=fixture()
    const {hash}=await snapshot(),original=state.value
    state[key]=val
    await assert.rejects(write(hash,2),{code:reason})
    assert.equal(state.value,original)
    assert.equal(state.closes,0)
    if(key==='failClose')assert.equal(state.aborts,1)
  }
})

test('external changes before, during or after the write cannot report success',async()=>{
  const {snapshot,state,write}=fixture()
  const {hash}=await snapshot()
  state.value=sample(7)
  await assert.rejects(write(hash,2),{code:'conflict'})
  assert.equal(state.opens,0)
  const next=await snapshot()
  const outside=sample(9)
  state.onWrite=()=>{state.value=outside}
  await assert.rejects(write(next.hash,2),{code:'conflict'})
  assert.equal(state.aborts,1)
  assert.equal(state.value,outside)
  state.onWrite=()=>{state.lock=true}
  await assert.rejects(write((await snapshot()).hash,2),{code:'locked'})
  assert.equal(state.aborts,2)
  assert.equal(state.closes,0)
  state.lock=false
  state.onWrite=null
  state.replaced=sample(10)
  await assert.rejects(write((await snapshot()).hash,2),{code:'conflict'})
})

test('concurrent writes share a web lock and reject a stale base; invalid bytes are refused',async()=>{
  const {snapshot,state,write}=fixture()
  const {hash}=await snapshot()
  await assert.rejects(write(hash,new Blob(['invalid'])),{code:'write'})
  await assert.rejects(write(hash,sample(1,'xls')),{code:'write'})
  const results=await Promise.allSettled([write(hash,2),write(hash,3)])
  assert.equal(results[0].status,'fulfilled')
  assert.equal(results[1].reason.code,'conflict')
  assert.equal(state.closes,1)
})

if(process.env.CKPARK_OPFS_TESTS==='1')test('Edge private filesystem, Web Locks and IndexedDB on loopback',async()=>{
  const run=require('./excel-browser.cjs')
  await run(async({p,writes})=>{
    if(!await p.evaluate(()=>typeof ExcelDisk!=='undefined'))await p.addScriptTag({url:'/excel-disk.js'})
    const a=await sample(1).arrayBuffer(),b=await sample(2).arrayBuffer()
    const result=await p.evaluate(async([a,b])=>{
      const dir=await navigator.storage.getDirectory()
      const handle=await dir.getFileHandle('시험.xlsx',{create:true})
      const first=await handle.createWritable()
      await first.write(new Uint8Array(a))
      await first.close()
      const orig=await ExcelDisk.snapshot(handle)
      const request={handle,dir,id:'simulation',expected:orig.hash,blob:new Blob([new Uint8Array(b)])}
      const saved=await ExcelDisk.write(request)
      const actual=await ExcelDisk.snapshot(handle)
      const [backup]=await ExcelDisk.backups(request.id)
      const prior=await backup.file.arrayBuffer()
      const conflict=await ExcelDisk.write(request).catch(e=>e.code)
      await dir.getFileHandle('~$'+handle.name,{create:true})
      const lock=await ExcelDisk.write({...request,expected:actual.hash,blob:orig.file}).catch(e=>e.code)
      return [saved.hash===actual.hash,orig.hash!==actual.hash,backup.hash===orig.hash,
        new Uint8Array(prior).every((n,i)=>n===a[i]),conflict,lock]
    },[Array.from(new Uint8Array(a)),Array.from(new Uint8Array(b))])
    assert.deepEqual(result,[true,true,true,true,'conflict','locked'])
    assert.equal(writes(),0)
  },[1350])
})
