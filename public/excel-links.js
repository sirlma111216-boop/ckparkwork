// A private index of permissioned handles. Never serialize it into the public calendar.
// Folder connections keep only paths and classification in IDB, not thousands of file copies.
const ExcelLinks=(()=>{
  const rows=new Map(),paths=new Map(),{kinds}=SheetPlan
  let opening,indexing=false,generation=0,last=0,refreshTimer,notice='',rootHandle
  const dbHandle=()=>opening ||= new Promise((resolve,reject)=>{
    const r=indexedDB.open('ckpark-linked-files',1)
    r.onupgradeneeded=()=>r.result.createObjectStore('index')
    r.onsuccess=()=>resolve(r.result)
    r.onerror=()=>reject(r.error)
  })
  async function update(items=[],remove=[]){
    const store=await dbHandle()
    return new Promise((resolve,reject)=>{
      const tx=store.transaction('index','readwrite'),s=tx.objectStore('index')
      tx.oncomplete=resolve
      tx.onabort=()=>reject(tx.error)
      for(const id of remove)s.delete(id)
      for(const item of items){
        const {dir,handle,...meta}=item
        if(!item.rootName)meta.handle=handle
        s.put(meta,item.id)
      }
    })
  }
  async function all(){
    const store=await dbHandle()
    return new Promise((resolve,reject)=>{
      const req=store.transaction('index').objectStore('index').getAll()
      req.onsuccess=()=>resolve(req.result)
      req.onerror=()=>reject(req.error)
    })
  }
  const key=(root,path)=>JSON.stringify([root,path])
  const alive=r=>!!r?.handle&&!r.missing
  const add=r=>{rows.set(r.id,r);if(r.rootName)paths.set(key(r.rootName,r.path),r)}
  const connectedPath=(root,path)=>alive(paths.get(key(root,path)))
  const reasons={
    password:['열기 암호','파일은 연결돼 있습니다. 암호가 필요한 자료는 Excel에서 직접 열어 보세요. 앱은 암호를 받거나 저장하지 않습니다.'],
    html:['웹 표(HTML)','확장자만 엑셀이고 내용은 웹 표입니다. 필요하면 Excel에서 열어 .xlsx 사본으로 저장하세요.'],
    large:['32MB 초과','파일 하나의 편집 한도는 32MB입니다. 원본은 Excel에서 확인하세요.'],
    binary:['XLSB','Excel에서 XLSX 또는 XLSM 사본으로 저장하면 앱에서 읽을 수 있습니다.'],
    permission:['권한 필요','업무 폴더의 읽기·쓰기 권한을 확인해 주세요.'],
    missing:['파일 위치 변경','이동 또는 삭제된 파일인지 확인한 뒤 폴더를 새로고침하세요.'],
    read:['일시적 읽기 오류','다른 프로그램에서 닫고 파일 동기화를 확인한 뒤 다시 검사하세요.'],
    format:['형식 확인','Excel에서 파일이 정상적으로 열리는지 확인하세요.']
  }
  function issue(r){
    if(!alive(r)||!r.rootName||!r.error)return null
    const code=Object.hasOwn(reasons,r.problemCode)?r.problemCode:/암호/.test(r.error)?'password':'format'
    const [label,help]=reasons[code]
    return {code,label,help}
  }
  const problem=(root,path)=>issue(paths.get(key(root,path)))
  function problems(){
    const totals=new Map()
    for(const r of paths.values()){
      const entry=issue(r)
      if(!entry)continue
      if(!totals.has(entry.code))totals.set(entry.code,{...entry,count:0})
      totals.get(entry.code).count++
    }
    return [...totals.values()].sort((a,b)=>b.count-a.count)
  }
  function describe(root,path){
    const r=paths.get(key(root,path))
    return !r?'연결 대기':r.error||[groups[r.g],r.ym,kinds[r.k],r.checked?'':'분류 중'].filter(Boolean).join(' · ')
  }
  const docs=()=>[...rows.values()].filter(r=>alive(r)&&!r.error)
    .map(r=>({id:r.id,linked:true,name:r.name,path:r.path,ym:r.ym,k:r.k,g:r.g,at:r.lastEdit||r.at||0,s:r.s,hash:r.hash,pinned:!!r.pinned}))
    .sort((a,b)=>b.at-a.at)
  const registered=()=>Object.entries(db.excel||{}).filter(([id])=>!rows.has(id)&&SheetStore.records.has(id))
    .map(([id,r])=>({...r,id,name:SheetStore.records.get(id).name,hash:SheetStore.records.get(id).hash}))
  function sources(){
    const linked=docs()
    const hashes=new Set(linked.filter(r=>r.hash).map(r=>[r.hash,r.g,r.ym,r.k].join(':')))
    return [...linked,...registered().filter(r=>!hashes.has([r.hash,r.g,r.ym,r.k].join(':')))].sort((a,b)=>b.at-a.at)
  }
  function progress(text){
    notice=text
    if(typeof StartGuide!=='undefined')StartGuide.update()
    if($('xl-index-progress'))$('xl-index-progress').textContent=text
    const box=$('xf-issues')
    if(box){
      const content=ExcelFolder.issues()
      if(content!==box.innerHTML)box.innerHTML=content
    }
  }
  function refresh(){
    ManualSync.discover()
    if($('writer')?.open||$('modal')?.open||ExcelInbox.busy||!document.body.classList.contains('ready'))return
    if(view===0&&typeof StartGuide!=='undefined')StartGuide.update()
    if(view===6&&$('xl-live')&&!$('lk-query')?.value&&document.activeElement!==$('lk-query')){
      $('xl-live').outerHTML=panel()
      if($('xl-month-index'))$('xl-month-index').outerHTML=ExcelDesk.monthIndex()
      progress(notice)
    }else if(view===0&&$('xl-live-day'))$('xl-live-day').outerHTML=dayPanel()
  }
  function indicate(){
    if(!refreshTimer)refreshTimer=setTimeout(()=>{refreshTimer=null;refresh()},1500)
  }
  function workerPool(){
    let worker,n=0
    const close=()=>{worker?.terminate();worker=null}
    return {close,run:job=>new Promise((resolve,reject)=>{
      if(++n%80===0)close()
      worker ||= new Worker('excel-worker.js')
      const fail=()=>{clearTimeout(timer);close();reject(Object.assign(Error('분류 중 오류가 발생했습니다.'),{code:'read'}))}
      const timer=setTimeout(fail,60000)
      worker.onmessage=({data})=>{
        clearTimeout(timer)
        if(data.error)reject(Object.assign(Error(data.error),{code:data.code}));else resolve(data.data)
      }
      worker.onerror=fail
      worker.postMessage(job)
    })}
  }
  function stamp(file){return {at:file.lastModified,size:file.size}}
  const feeRow=r=>['feeTotal','feeDetail'].includes(r.k)
  function classified(r,info,file){
    r.relations=info.relations
    Object.assign(r,stamp(file),{hash:info.hash,sheets:info.sheets,checked:true,error:'',problemCode:'',warnings:info.warnings,flowMonths:info.flowMonths})
    if(!r.fixed)Object.assign(r,{g:info.g,k:info.kind,ym:info.ym,s:info.warnings.length||info.confidence==='low'?'review':'ok'})
    if(feeRow(r))r.feeChecked=true
  }
  async function examine(r,worker,force=false){
    const before=r.hash
    try{
      const file=await r.handle.getFile()
      if(!force&&(!feeRow(r)||r.feeChecked||r.error)&&r.checked&&(r.relations?.audit||r.error)&&r.at===file.lastModified&&r.size===file.size&&(!r.error||r.skip&&r.problemCode)&&
        (!['monthly','ledger','report'].includes(r.k)||r.flowMonths||r.skip))return false
      Object.assign(r,stamp(file),{skip:false})
      if(file.size>33554432)throw Object.assign(Error('32MB 초과 · Excel에서 확인'),{code:'large'})
      if(/\.xlsb$/i.test(file.name))throw Object.assign(Error('XLSB · XLSX로 저장 후 연결'),{code:'binary'})
      const info=await worker.run({file,path:r.path,ym:r.ym,action:'scan'})
      if(r.hash!==before)return false
      if(before&&before!==info.hash)r.changed=true
      classified(r,info,file)
    }catch(e){
      if(r.hash!==before)return false
      r.problemCode=Object.hasOwn(reasons,e.code)?e.code:e.name==='NotFoundError'?'missing':
        ['SecurityError','NotAllowedError'].includes(e.name)?'permission':'read'
      r.error=e.name==='Error'?e.message:reasons[r.problemCode][1]
      r.checked=true;r.skip=['large','binary','password','format','html'].includes(r.problemCode)&&!!r.at
    }
    return true
  }
  async function process(list,gen,retry=false){
    let next=0,done=0,bad=0
    const jobs=async()=>{
      const client=workerPool()
      let changed=[]
      try{
        while(next<list.length&&gen===generation){
          const r=list[next++]
          const dirty=await examine(r,client,retry)
          if(gen!==generation)return
          if(dirty)changed.push(r)
          if(r.error)bad++
          if(++done%32===0||done===list.length){
            progress(`${list.length.toLocaleString()}개 ${retry?'재검사':'연결'} · ${done.toLocaleString()}개 확인 · 읽기 제한 ${bad}개`)
            if(dirty)indicate()
          }
          if(changed.length>=32){await update(changed);changed=[]}
        }
        if(changed.length&&gen===generation)await update(changed)
      }finally{client.close()}
    }
    try{
      await Promise.all([jobs(),jobs()])
      if(gen!==generation)return
      const total=retry?[...paths.values()].filter(alive).length:list.length
      progress(`${total.toLocaleString()}개 연결 · 사용 가능 ${(total-bad).toLocaleString()}개 · 열기 제한 ${bad.toLocaleString()}개`)
    }catch{if(gen===generation)progress('일부 분류 정보를 저장하지 못했습니다. 브라우저 저장 공간과 권한을 확인하세요.')}
    finally{
      if(gen===generation){indexing=false;last=Date.now();refresh();if(typeof StartGuide!=='undefined')StartGuide.update()}
    }
  }
  async function retryErrors(){
    if(indexing)return alert('현재 파일을 확인하고 있습니다. 분류가 끝나면 다시 검사할 수 있습니다.')
    const list=[...paths.values()].filter(issue)
    if(!list.length)return
    indexing=true
    progress('읽기 제한 파일 '+list.length.toLocaleString()+'개 다시 확인 중…')
    await process(list,++generation,true)
  }
  async function indexFolder(root,files,{partial=false}={}){
    await initial
    if(rootHandle&&!await rootHandle.isSameEntry(root))await unlinkFolder()
    rootHandle=root
    const gen=++generation,found=new Set(),list=[],added=[]
    indexing=true
    for(const link of files){
      const {handle,rootName,path}=link
      if(!handle||handle.name.startsWith('~$')||!(/\.xls[xmb]?$/i).test(handle.name))continue
      const k=key(rootName,path)
      if(found.has(k))continue
      found.add(k)
      let r=paths.get(k)
      if(!r){
        r={...ExcelClassify.hint(path,selected.slice(0,7)),id:crypto.randomUUID(),s:'review',checked:false}
        Object.assign(r,link,{name:handle.name})
        add(r);added.push(r)
      }else Object.assign(r,link,{missing:false})
      list.push(r)
    }
    if(!partial)for(const [k,r] of paths)if(!found.has(k))r.missing=true
    list.sort((a,b)=>Number(b.ym===selected.slice(0,7))-Number(a.ym===selected.slice(0,7))||b.ym.localeCompare(a.ym)||Number(!!a.checked)-Number(!!b.checked))
    progress(`${list.length.toLocaleString()}개 연결 · 분류 중에도 파일을 열 수 있습니다.`)
    refresh()
    try{
      for(let i=0;i<added.length&&gen===generation;i+=200)await update(added.slice(i,i+200))
      if(gen===generation)process(list,gen)
    }catch(e){indexing=false;progress('연결 목록을 보관하지 못했습니다. 브라우저 저장 공간을 확인하세요.');throw e}
  }
  async function unlinkFolder(){
    generation++;indexing=false;rootHandle=null
    const ids=[...paths.values()].map(r=>r.id)
    for(const id of ids)rows.delete(id)
    paths.clear()
    await update([],ids)
    progress('');refresh()
  }
  async function importFiles(files){
    await initial
    const client=workerPool()
    try{
      for(const link of files){
        const {handle}=link
        let r
        for(const candidate of rows.values())if(alive(candidate)&&candidate.name===handle.name&&await handle.isSameEntry(candidate.handle)){r=candidate;break}
        if(!r){
          r={...link,...ExcelClassify.hint(handle.name,selected.slice(0,7)),name:handle.name,id:crypto.randomUUID(),s:'review'}
          add(r)
        }
        await examine(r,client);await update([r])
        if(files.length===1&&!r.error)details(r.id)
      }
    }finally{client.close();refresh()}
  }
  async function pick(){
    try{
      const handles=await window.showOpenFilePicker({multiple:true,types:[{description:'엑셀',accept:{'application/vnd.ms-excel':['.xls','.xlsx','.xlsm']}}]})
      await importFiles(handles.map(handle=>({handle,path:handle.name,rootName:''})))
    }catch(e){if(e.name!=='AbortError')alert('파일을 연결할 수 없습니다. 브라우저 설정과 권한을 확인하세요.')}
  }
  async function read(id){
    const r=rows.get(id)
    if(!r)return SheetStore.get(id)
    if(!alive(r))throw Error('파일 위치를 확인하고 업무 폴더를 다시 연결하세요.')
    if(r.error)throw Error(r.error)
    const snapshot=await ExcelDisk.snapshot(r.handle)
    if(snapshot.file.size>33554432)throw Error('파일이 32MB를 넘습니다.')
    if(snapshot.hash!==r.hash){
      const info=await SheetStore.run({action:'scan',file:snapshot.file,path:r.path,ym:r.ym})
      if(r.hash)r.changed=true
      classified(r,info,snapshot.file)
      await update([r])
    }
    return {...r,...snapshot,linked:true}
  }
  async function write(id,expected,blob,day,refs){
    const r=rows.get(id)
    if(!alive(r))throw Error('파일 연결이 해제되었습니다.')
    if(blob.size>33554432)throw Error('작성본이 32MB를 초과해 자동 저장을 중단했습니다. 사본을 내려받아 확인하세요.')
    const next=await ExcelDisk.write({handle:r.handle,dir:r.dir,id,expected,blob})
    Object.assign(r,stamp(next.file),{hash:next.hash,lastEdit:Date.now(),lastDay:day,changed:false,fixed:true,refs,checked:true,error:''})
    if(feeRow(r)){
      try{
        const info=await SheetStore.run({action:'scan',file:next.file,path:r.path,ym:r.ym})
        if(info.hash===r.hash){
          classified(r,info,next.file)
          r.s=info.warnings.length||info.kind!==r.k||info.ym!==r.ym?'review':'ok'
        }
      }catch{r.feeChecked=false}
    }
    if(['ledger','report'].includes(r.k)&&day&&!r.flowMonths?.includes(day.slice(0,7))){
      // Refresh from worksheet dates, never infer a period from an editor selection.
      try{r.flowMonths=(await SheetStore.run({action:'scan',file:next.file,path:r.path,ym:r.ym})).flowMonths}catch{r.flowMonths=undefined}
    }
    await update([r])
    return next
  }
  function newMonth(template,ym){
    if(template.g!==2||template.k!=='monthly')throw Error('병원 월간 양식을 확인하세요.')
    return newPeriod(template,ym+'-01')
  }
  async function newPeriod(template,day){
    const {rootName,id,g,k,hash}=template,ym=day.slice(0,7)
    if(!template.dir||!rootName||indexing||!/^\d{4}-(?:0[1-9]|1[012])-\d\d$/.test(day)||iso(date(day))!==day)
      throw Error('폴더 분류를 마친 뒤 작성일을 확인하세요.')
    const name=NextBooks.name(g,k,ym)
    return navigator.locks.request('ckpark-new-month-'+ym,async()=>{
      const src=await read(id)
      if(src.g!==g||src.k!==k||src.hash!==hash||src.rootName!==rootName||src.dir!==template.dir)throw Error('기준 장부가 바뀌었습니다. 다시 대조하세요.')
      const valid=()=>!indexing&&rows.get(id)===template&&alive(template)&&template.hash===hash&&
        ![...rows.values()].some(r=>alive(r)&&r.g===g&&r.k===k&&NextBooks.belongs(r,ym))
      if(!valid())throw Error('같은 달 장부 또는 폴더 변경을 확인하세요.')
      const blob=await NextBooks.create(src,day)
      const {dir,prefix}=await NextBooks.folder(src,ym)
      const file=new File([blob],name),dest=[...prefix,name].join('/')
      const info=await SheetStore.run({action:'scan',file,path:dest,ym})
      if(info.kind!==k||info.g!==g||!info.flowMonths?.includes(ym))throw Error('새 장부의 사업장과 귀속월을 확인할 수 없습니다.')
      if(!valid()||(await ExcelDisk.snapshot(src.handle)).hash!==hash)throw Error('기준 장부가 바뀌었습니다. 다시 대조하세요.')
      const exists=Error('같은 이름의 파일이 있습니다. 폴더를 새로고침하세요.')
      try{await dir.getFileHandle(name);throw exists}catch(e){if(e.name!=='NotFoundError')throw e}
      const handle=await dir.getFileHandle(name,{create:true})
      if((await handle.getFile()).size)throw exists
      const stream=await handle.createWritable({mode:'exclusive'})
      try{
        await stream.write(blob)
        if((await handle.getFile()).size)throw exists
        await stream.close()
      }catch(e){await stream.abort().catch(()=>{});throw e}
      const snapshot=await ExcelDisk.snapshot(handle)
      if(snapshot.hash!==info.hash)throw Error('생성된 파일을 다시 확인하세요.')
      const row={id:crypto.randomUUID(),dir,handle,path:dest,rootName,name}
      classified(row,info,snapshot.file)
      await update([row]);add(row)
      return row
    })
  }
  async function launch(id,direct=false,plain=false,day=''){
    const r=rows.get(id)
    if(!alive(r))return alert('업무 폴더와 파일 위치를 확인하세요.')
    try{
      if(await r.handle.queryPermission({mode:'readwrite'})!=='granted'){
        if(await r.handle.requestPermission({mode:'readwrite'})!=='granted')throw Error('연결 파일에 대한 읽기와 쓰기 권한을 허용하세요.')
      }
      if(!r.checked||r.error){
        const client=workerPool()
        try{await examine(r,client,true);await update([r])}finally{client.close()}
      }
      if(r.error)throw Error(r.error)
      const code=!plain&&FormStudio.codeFor(r.k)||'workbook'
      if($('writer').open)return
      FormStudio.open(code,id,'',direct,day)
    }catch(e){alert(e.name==='Error'?e.message:'파일 접근 권한을 확인하세요.')}
  }
  function openPath(root,path){
    const r=paths.get(key(root,path))
    if(!r)return alert('폴더 목록을 새로 확인하세요.')
    details(r.id)
  }
  async function pin(id){
    const r=rows.get(id)
    if(!r)return
    r.pinned=!r.pinned
    await update([r])
    if($('lk-pin'))$('lk-pin').textContent=r.pinned?'★ 오늘 실행에서 고정 해제':'☆ 오늘 실행에 고정'
    if($('lk-query')?.value)search($('lk-query').value)
    else if($('xl-live'))$('xl-live').outerHTML=panel()
  }
  function details(id){
    const r=rows.get(id)
    if(!r)return
    const reason=issue(r)
    if(reason){
      show('엑셀 파일 정보',`<div class="lk-details"><h3>${esc(r.name)}</h3><small>${esc(r.path)}</small>
        <p class="xl-warn"><strong>${esc(reason.label)}</strong></p>
        <p>${esc(reason.help)}</p><small>이 파일은 자동 작성 및 입금 대조에서 제외됩니다. 원본은 그대로 유지됩니다.</small>
        <div class="bar"><button class="xl-outline" id="lk-issues-back">같은 원인 목록 보기</button></div></div>`)
      $('lk-issues-back').onclick=()=>{$('modal').close();ExcelFolder.browse(reason.code)}
      return
    }
    const options=(vals,x)=>vals.map(([k,label])=>`<option value="${esc(k)}" ${String(k)===String(x)?'selected':''}>${esc(label)}</option>`).join('')
    show('연결한 엑셀 파일',`<div class="lk-details"><h3>${esc(r.name)}</h3><small>${esc(r.path)}</small>
      <p class="${r.error?'late':'accent'}">${esc(r.error||'작성 화면의 입력 내용이 이 파일에 자동 저장됩니다. 최초 원본과 직전 사본은 이 브라우저에서 보관합니다.')}</p>
      <form id="lk-settings"><div class="xl-fields">
      <label>사업장<select id="lk-g">${options([2,1,3,0].map(g=>[g,groups[g]]),r.g)}</select></label>
      <label>자료 종류<select id="lk-k">${options(Object.entries(kinds),r.k)}</select></label>
      <label>귀속월<input type="month" required id="lk-m" value="${r.ym}" min="1900-01" max="9998-12"></label></div>
      <div class="bar"><button class="xl-outline" type="submit">분류 저장</button>
      <button type="button" id="lk-plan">일정에 연결</button></div></form>
      <div class="bar"><button class="primary" id="lk-edit">바로 작성</button>
      <button onclick="ExcelLinks.launch('${id}',false)">작성일·참고 자료</button>
      <button onclick="ExcelLinks.launch('${id}',true,true)">셀 직접 편집</button></div>
      <button id="lk-pin" class="accent" onclick="ExcelLinks.pin('${id}')">${r.pinned?'★ 오늘 실행에서 고정 해제':'☆ 오늘 실행에 고정'}</button>
      <div id="lk-copies"></div>
      ${r.rootName?'':`<button class="late" onclick="ExcelLinks.detach('${id}')">파일 연결 해제</button>`}</div>`)
    const change=async()=>{
      if(!$('lk-settings').reportValidity())return
      Object.assign(r,{k:$('lk-k').value,ym:$('lk-m').value,g:+$('lk-g').value,s:'ok',fixed:true})
      await update([r]);$('modal').close();render()
      return true
    }
    $('lk-settings').onsubmit=e=>{e.preventDefault();change().catch(()=>alert('분류를 저장하지 못했습니다.'))}
    $('lk-plan').onclick=async()=>{
      if(!confirm('공개 일정에 사업장, 종류와 귀속월을 연결할까요? 파일명과 셀 내용은 공유되지 않습니다.'))return
      if(await change())await ExcelInbox.attach(r)
    }
    $('lk-edit').onclick=()=>launch(id,true)
    const box=$('lk-copies')
    ExcelDisk.backups(id).then(items=>{
      if(!items.length)return
      box.innerHTML='<p>자동 보관된 사본</p>'
      for(const item of items){
        const b=document.createElement('button')
        b.textContent=(item.original?'첫 원본':'직전 파일')+' · '+new Date(item.at).toLocaleString('ko-KR')+' ↓'
        b.onclick=()=>{
          const a=document.createElement('a')
          a.href=URL.createObjectURL(item.file);a.download='백업_'+item.file.name;a.click()
          setTimeout(()=>URL.revokeObjectURL(a.href),30000)
        }
        box.append(b)
      }
    }).catch(()=>box.textContent='보관된 사본을 읽지 못했습니다.')
  }
  async function detach(id){
    const r=rows.get(id)
    if(!r||r.rootName||!confirm('파일 연결만 해제할까요? PC의 파일은 유지됩니다.'))return
    await update([],[id]);rows.delete(id);$('modal').close();render()
  }
  function panel(){
    const links=docs(),ym=selected.slice(0,7)
    const list=links.filter(r=>group<0||r.g===group).sort((a,b)=>
      Number(b.pinned)-Number(a.pinned)||Number(!!rows.get(b.id).lastEdit)-Number(!!rows.get(a.id).lastEdit)||Number(b.ym===ym)-Number(a.ym===ym)||b.at-a.at)
    if(!rows.size)return '<div id="xl-live"></div>'
    return `<section id="xl-live" class="xl-box"><div class="bar"><h3 class="grow">연결 장부 · 바로 작성</h3>
      <small>회사 PC의 엑셀 파일에 자동 저장</small></div>
      <small>파일명을 눌러 자주 쓰는 장부를 오늘 실행에 고정하세요. 백업과 분류도 확인할 수 있습니다.</small>
      <div class="lk-rows" id="lk-recent">${list.slice(0,6).map(r=>line(r)).join('')||'<small>작업할 폴더의 권한과 사업장 필터를 확인하세요.</small>'}</div>
      <input type="search" id="lk-query" value="" placeholder="파일명 · 폴더 · 종류로 전체 검색" aria-label="연결 파일 검색" oninput="ExcelLinks.search(this.value)">
      <div class="lk-rows" id="lk-hits"></div></section>`
  }
  function line(r){
    const meta=rows.get(r.id)
    return `<div class="lk-row"><button class="lk-info" title="${esc(r.path)}" onclick="ExcelLinks.details('${r.id}')"><b>${r.pinned?'★ ':''}${esc(r.name)}</b>
      <small>${esc(groups[r.g])} · ${esc(kinds[r.k])} · ${r.ym}${meta.lastDay?' · 작성 '+meta.lastDay:''} · 설정 ›</small></button>
      <button class="xl-outline" onclick="ExcelLinks.launch('${r.id}',true)">${meta.lastDay?'이어 쓰기':'바로 작성'}</button></div>`
  }
  function search(q){
    const terms=q.toLowerCase().split(/\s+/).filter(Boolean)
    $('lk-recent').hidden=!!terms.length
    const results=terms.length?docs().filter(r=>terms.every(t=>(r.path+' '+kinds[r.k]+' '+groups[r.g]+' '+r.ym).toLowerCase().includes(t))):[]
    $('lk-hits').innerHTML=terms.length?`<small>검색 ${results.length}개${results.length>30?' · 최근 30개 표시':''}</small>`+results.slice(0,30).map(line).join(''):''
  }
  function dayPanel(){
    const list=docs().filter(r=>(group<0||r.g===group)&&(r.pinned||['ledger','report'].includes(r.k)||rows.get(r.id).lastEdit))
    const seen=new Set()
    const selectedMonth=selected.slice(0,7)
    const match=r=>NextBooks.belongs(rows.get(r.id),selectedMonth)
    const available=new Set(list.filter(match).map(r=>r.g+r.k))
    const top=list.sort((a,b)=>Number(match(b))-Number(match(a))||Number(b.pinned)-Number(a.pinned)||b.at-a.at)
      .filter(r=>{
        const k=r.g+r.k
        const periods=rows.get(r.id).flowMonths
        if(!match(r)&&(available.has(k)||periods?.length&&!periods.some(m=>m.slice(0,4)===selectedMonth.slice(0,4))))return false
        if(!r.pinned&&(seen.has(k)||(!rows.get(r.id).lastEdit&&!match(r))))return false
        seen.add(k);return true
      }).slice(0,Math.max(5,list.filter(r=>r.pinned).length))
    return `<div id="xl-live-day">${top.length||list.length?`<div class="xl-alert"><b>연결 장부 · 바로 작성</b>${top.map(r=>`<button title="${esc(r.path)}" onclick="ExcelLinks.launch('${r.id}',true)">${r.pinned?'★ ':''}${esc(groups[r.g])} · ${esc(r.name)} ›</button>`).join('')}<button class="period-launch" onclick="PeriodDesk.open(+selected.slice(8)<=7?month(selected,-1).slice(0,7):selected.slice(0,7))">${+selected.slice(8)<=7?'전월 마감 · 새 장부':'월마감 · 연마감'} ›</button></div>`:''}</div>`
  }
  async function clear(){
    generation++;indexing=false
    await ExcelFolder.forget({confirm:false})
    rows.clear();paths.clear();rootHandle=null
    const store=await dbHandle()
    await new Promise((resolve,reject)=>{
      const t=store.transaction('index','readwrite')
      t.objectStore('index').clear()
      t.oncomplete=resolve;t.onabort=()=>reject(t.error)
    })
    await ExcelDisk.clear()
  }
  const initial=all().then(list=>list.forEach(add)).catch(()=>progress('기기 저장소를 확인하세요.'))
  let scanning=false
  async function sync(){
    if(document.hidden||scanning||indexing||Date.now()-last<30000||$('writer').open||!document.body.classList.contains('ready'))return
    scanning=true
    try{
      await initial
      const root=await ExcelFolder.root()
      if(root)await ExcelFolder.rescan(root)
      else refresh()
    }catch{progress('폴더 연결 상태와 권한을 확인하세요.')}
    finally{last=Date.now();scanning=false}
  }
  function start(){
    sync()
    setInterval(sync,75000)
    window.addEventListener('focus',sync)
    document.addEventListener('visibilitychange',sync)
  }
  return {rows,docs,sources,indexFolder,unlinkFolder,importFiles,pick,describe,problem,problems,retryErrors,connectedPath,read,write,newMonth,newPeriod,openPath,launch,details,detach,panel,search,dayPanel,clear,start,refresh,pin,workerPool,get notice(){return notice},get indexing(){return indexing}}
})()
