// Review and write a verified pair under the same locks as editor autosave.
// No payment fields, Excel contents or document names go to the schedule API.
const FeeRepair=(()=>{
  const conflict=()=>Error('점검 후 파일이 바뀌었습니다. 기존 파일을 유지했습니다.')
  async function apply(b){
    const pair=[b.src,b.peer],ym=pair[0]?.ym
    if(!b.repairs?.length||pair[0]?.id===pair[1]?.id||!navigator.locks||
       pair.some((x,i)=>!x?.id||!x.hash||x.g!==1||x.ym!==ym||x.k!==(i?'feeDetail':'feeTotal')||!x.dir||!x.handle||!/\.xlsx$/i.test(x.name)))throw conflict()
    const ids=pair.map(x=>x.id).sort()
    const locked=(i=0)=>i<ids.length?navigator.locks.request('ckpark-flow-'+ids[i],()=>locked(i+1)):save()
    async function save(){
      if(ExcelLinks.indexing||ExcelFolder.state().busy||!await pair[0].dir.isSameEntry(pair[1].dir)||
        await pair[0].handle.isSameEntry(pair[1].handle))throw conflict()
      const rows=await Promise.all(pair.map(x=>ExcelLinks.read(x.id)))
      for(const [i,r] of rows.entries()){
        if(!r||r.hash!==pair[i].hash||r.k!==pair[i].k||r.ym!==ym||r.g!==1||
          !await r.handle.isSameEntry(pair[i].handle))throw conflict()
        if(await r.handle.queryPermission({mode:'readwrite'})!=='granted')throw Error('엑셀 폴더 쓰기 권한을 허용하세요.')
        try{
          await r.dir.getFileHandle('~$'+r.name,{create:false})
          throw Error('Excel에 열려 있는 파일이 있습니다.')
        }catch(e){if(e.name!=='NotFoundError')throw e}
      }
      const job={action:'fee-repair',file:rows[0].file,peer:rows[1].file,ym}
      const plan=await SheetStore.run(job)
      if(!plan||JSON.stringify(plan.labels)!==JSON.stringify(b.repairs))throw conflict()
      const after=[],written=[]
      for(const [i,feeFixes] of [plan.total,plan.detail].entries()){
        const r=rows[i]
        after.push(feeFixes.length?await FormExport.create(r.file,{feeFixes}):r.file)
      }
      const test=await SheetStore.run({...job,after})
      if(!test?.ok)throw Error('교정 전후의 셀 대조에 실패해 파일을 저장하지 않았습니다.')
      async function checkTarget(r){
        const current=ExcelLinks.rows.get(r.id)
        if(!current||!await r.handle.isSameEntry(current.handle)||current!==ExcelLinks.rows.get(r.id)||
           ExcelLinks.indexing||ExcelFolder.state().busy)throw conflict()
      }
      try{
        for(const [i,r] of rows.entries()){
          if(after[i]===r.file)continue
          const hash=Array.from(new Uint8Array(await crypto.subtle.digest('SHA-256',await after[i].arrayBuffer())),n=>n.toString(16).padStart(2,'0')).join('')
          await checkTarget(r)
          written.push({r,hash})
          const saved=await ExcelLinks.write(r.id,r.hash,after[i],r.lastDay,r.refs)
          if(saved.hash!==hash)throw conflict()
        }
        for(const r of rows){
          const hash=written.find(t=>t.r===r)?.hash||r.hash
          if((await ExcelDisk.snapshot(r.handle)).hash!==hash)throw conflict()
        }
      }catch(err){
        let failed=false
        for(const {r,hash} of written.reverse()){
          try{
            const current=await ExcelDisk.snapshot(r.handle)
            if(current.hash===r.hash)continue
            if(current.hash!==hash)throw conflict()
            await checkTarget(r)
            await ExcelLinks.write(r.id,hash,r.file,r.lastDay,r.refs)
          }catch{failed=true}
        }
        if(failed)throw Error('일부 파일 상태가 바뀌어 복원 확인이 필요합니다. 두 파일과 변경 전 백업을 확인하세요.')
        throw err
      }
    }
    return locked()
  }
  return {apply}
})()
