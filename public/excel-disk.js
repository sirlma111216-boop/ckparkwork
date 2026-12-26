// Linked workbooks use the File System Access API. Never send names, handles,
// backup bytes or hashes to the shared workspace.
const ExcelDisk=(()=>{
  'use strict'
  const messages={
    conflict:'PC의 엑셀 파일이 변경됐습니다. 덮어쓰기를 중단했습니다. 최신 파일과 입력 내용을 확인하세요.',
    permission:'파일을 수정할 권한이 없습니다. 연결한 파일이나 폴더에 다시 권한을 허용하세요.',
    locked:'파일이 사용 중입니다. Excel이나 다른 프로그램에서 파일을 닫은 뒤 다시 저장하세요.',
    missing:'파일을 찾을 수 없습니다. 이동하거나 이름을 바꿨다면 다시 연결하세요.',
    storage:'이 기기에 엑셀 백업을 저장하지 못했습니다. 브라우저의 저장 공간과 권한을 확인하세요.',
    write:'PC 파일에 저장됐는지 확인하지 못했습니다. 엑셀 파일과 보관된 입력을 확인하세요.'
  }
  const error=code=>Object.assign(new Error(messages[code]),{code})
  function translate(e){
    if(Object.hasOwn(messages,e?.code))return e
    if(['NotAllowedError','SecurityError'].includes(e?.name))return error('permission')
    if(['NotFoundError','TypeMismatchError'].includes(e?.name))return error('missing')
    if(['NoModificationAllowedError','NotReadableError'].includes(e?.name))return error('locked')
    return error('write')
  }

  // Only two distinct before-images are retained per link. A transaction that
  // fails for quota or policy reasons must never allow a disk change to follow.
  let opening
  function database(){
    if(!opening){
      opening=new Promise((resolve,reject)=>{
        const req=indexedDB.open('ckpark-excel-backups',1)
        req.onupgradeneeded=()=>req.result.createObjectStore('copies')
        req.onerror=req.onblocked=()=>reject(error('storage'))
        req.onsuccess=()=>{
          const db=req.result
          db.onversionchange=()=>{db.close();opening=null}
          db.onclose=()=>{opening=null}
          resolve(db)
        }
      }).catch(e=>{opening=null;throw e})
    }
    return opening
  }
  async function transaction(mode,run){
    try{
      const db=await database()
      return await new Promise((resolve,reject)=>{
        const tx=db.transaction('copies',mode,{durability:'strict'})
        let result
        tx.oncomplete=()=>resolve(result)
        tx.onabort=()=>reject(error('storage'))
        run(tx.objectStore('copies'),value=>{result=value})
      })
    }catch{throw error('storage')}
  }
  const backups=id=>transaction('readonly',(store,done)=>{
    const req=store.get(id)
    req.onsuccess=()=>done(req.result||[])
  })
  const forget=id=>transaction('readwrite',store=>store.delete(id))
  const clear=()=>transaction('readwrite',store=>store.clear())
  const remember=(id,current)=>transaction('readwrite',store=>{
    const req=store.get(id)
    req.onsuccess=()=>{
      const original=req.result?.find(item=>item.original)
      const copy={...current,at:Date.now(),original:!original||original.hash===current.hash}
      store.put(copy.original?[copy]:[copy,original],id)
    }
  })

  async function digest(bytes){
    const hash=await crypto.subtle.digest('SHA-256',bytes)
    return Array.from(new Uint8Array(hash),v=>v.toString(16).padStart(2,'0')).join('')
  }
  async function checkPermission(handle,mode){
    if(!handle)throw error('missing')
    if(await handle.queryPermission({mode})!=='granted')throw error('permission')
  }
  async function snapshot(handle){
    try{
      await checkPermission(handle,'read')
      const raw=await handle.getFile()
      const bytes=await raw.arrayBuffer()
      // The browser can invalidate the original File when the disk file changes.
      const file=new File([bytes],raw.name,{type:raw.type,lastModified:raw.lastModified})
      return {file,hash:await digest(bytes)}
    }catch(e){throw translate(e)}
  }
  async function checkDirectory(handle,dir){
    if(!dir)return
    await checkPermission(dir,'read')
    const actual=await dir.getFileHandle(handle.name,{create:false})
    if(!await handle.isSameEntry(actual))throw error('missing')
    try{
      await dir.getFileHandle('~$'+handle.name,{create:false})
      throw error('locked')
    }catch(e){
      if(e.name!=='NotFoundError')throw e
    }
  }
  async function checkCurrent(handle,dir,expected){
    await checkPermission(handle,'readwrite')
    const current=await snapshot(handle)
    if(current.hash!==expected)throw error('conflict')
    await checkDirectory(handle,dir)
    return current
  }
  async function workbook(blob,name){
    const signature=/\.xls$/i.test(name)?[208,207,17,224,161,177,26,225]:
      /\.xls[xm]$/i.test(name)?[80,75,3,4]:null
    if(!signature||name.startsWith('~$')||!blob?.size)throw error('write')
    const prefix=new Uint8Array(await blob.slice(0,8).arrayBuffer())
    if(!signature.every((v,i)=>v===prefix[i]))throw error('write')
  }
  async function write({handle,dir,expected,blob,id}){
    try{
      if(!handle?.name)throw error('missing')
      if(!id||!expected)throw error('write')
      await workbook(blob,handle.name)
      const next=await digest(await blob.arrayBuffer())
      const lock=await digest(new TextEncoder().encode(handle.name.normalize().toLowerCase()))
      return await navigator.locks.request('ckpark-excel-'+lock,{mode:'exclusive'},async()=>{
        const current=await checkCurrent(handle,dir,expected)
        if(next===expected)return current
        await workbook(current.file,handle.name)
        await remember(id,current)
        await checkPermission(handle,'readwrite')
        const stream=await handle.createWritable({mode:'exclusive',keepExistingData:false})
        try{
          // Writes target the browser's swap file. Recheck the actual workbook
          // immediately before publishing, after all potentially slow I/O.
          await stream.write(blob)
          await checkCurrent(handle,dir,expected)
          await stream.close()
        }catch(e){
          try{await stream.abort()}catch{}
          throw e
        }
        const saved=await snapshot(handle)
        if(saved.hash!==next)throw error('conflict')
        return saved
      })
    }catch(e){throw translate(e)}
  }
  return {snapshot,write,backups,forget,clear}
})()
