// This store is deliberately independent of the D1 snapshot and backup.
const SheetStore=(()=>{
  const records=new Map()
  let opening
  function database(){
    return opening ||=new Promise((resolve,reject)=>{
      const req=indexedDB.open('ckpark-local-excel',1)
      req.onupgradeneeded=()=>req.result.createObjectStore('files')
      req.onsuccess=()=>resolve(req.result)
      req.onerror=()=>reject(req.error)
    })
  }
  async function get(id) {
    const db=await database()
    return new Promise((resolve,reject)=>{
      const q=db.transaction('files').objectStore('files').get(id)
      q.onsuccess=()=>resolve(q.result)
      q.onerror=()=>reject(q.error)
    })
  }
  async function commit(entries=[],deletions=[]){
    const db=await database()
    await new Promise((resolve,reject)=>{
      const tx=db.transaction('files','readwrite'),store=tx.objectStore('files')
      tx.oncomplete=resolve
      tx.onabort=()=>reject(tx.error)
      for(const k of deletions){
        store.delete(k)
        if(!k.startsWith('draft:'))store.delete(IDBKeyRange.bound('draft:'+k+':','draft:'+k+':\uffff'))
      }
      for(const [k,v] of entries)store.put(v,k)
    })
    for(const k of deletions)records.delete(k)
    for(const [k,v] of entries)if(!v.results&&!v.draft&&!v.flow){const {file,...info}=v;records.set(k,info)}
  }
  async function load(){
    const db=await database()
    await new Promise((resolve,reject)=>{
      const req=db.transaction('files').objectStore('files').openCursor()
      req.onerror=()=>reject(req.error)
      req.onsuccess=()=>{
        const cur=req.result
        if(!cur)return resolve()
        const {file,results,...info}=cur.value
        if(!results&&!info.draft&&!info.flow)records.set(cur.key,info)
        cur.continue()
      }
    })
  }
  async function clear(){
    const db=await database()
    await new Promise((resolve,reject)=>{
      const tx=db.transaction('files','readwrite')
      tx.oncomplete=resolve
      tx.onabort=()=>reject(tx.error)
      tx.objectStore('files').clear()
    })
    records.clear()
  }
  function run(input) {
    return new Promise((resolve,reject)=>{
      const worker=new Worker(input.action==='manual'?'manual-worker.js':'excel-worker.js')
      const timer=setTimeout(()=>finish(null,'분석 시간이 초과되었습니다. 파일을 나눠서 등록하세요.'),90000)
      function finish(data,error){
        clearTimeout(timer)
        worker.terminate()
        if(error)reject(new Error(error))
        else resolve(data)
      }
      worker.onmessage=({data})=>finish(data.data,data.error)
      worker.onerror=()=>finish(null,'분석 도구를 시작하지 못했습니다. 새로고침 후 다시 시도하세요.')
      worker.postMessage(input)
    })
  }
  async function prefix(name){
    const db=await database()
    return new Promise((resolve,reject)=>{
      const req=db.transaction('files').objectStore('files').getAll(IDBKeyRange.bound(name,name+'\uffff'))
      req.onsuccess=()=>resolve(req.result)
      req.onerror=()=>reject(req.error)
    })
  }
  return {records,get,commit,load,clear,run,prefix}
})()
