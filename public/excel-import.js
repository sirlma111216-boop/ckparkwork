// Stage classifications before publishing the small status index. The worker
// never calls the workspace API, including when a file fails to parse.
const ExcelInbox=(()=>{
  const staged=[]
  let page=0
  const pageSize=25
  const {kinds,keyFor,defaults,inspect}=SheetPlan
  const {records,commit,get,run}=SheetStore
  let busy='',message='',failed=false,available=true
  const initial=SheetStore.load().catch(()=>{available=false}).then(()=>{
    if(view===6&&document.body.classList.contains('ready'))render()
  })
  const uid=()=>crypto.randomUUID()
  const validYm=v=>/^(19\d\d|[2-9]\d{3})-(0[1-9]|1[012])$/.test(v)&&+v.slice(0,4)<9999
  const isBook=k=>['bank','receipt','cash'].includes(k)
  const setBusy=msg=>{busy=msg;window.excelBusy=!!busy}
  const options=(dict,value)=>Object.entries(dict).map(([k,v])=>`<option value="${k}"${k==value?' selected':''}>${esc(v)}</option>`).join('')
  function fields(x,id,action) {
    return `<div class="xl-fields">
      <label>사업장<select id="xg${id}" onchange="${action}">${options(groups,x.g)}</select></label>
      <label>자료 종류<select id="xk${id}" onchange="${action}">${options(kinds,x.k)}</select></label>
      <label>귀속월<input type="month" required id="xm${id}" min="1900-01" max="9998-12" value="${esc(x.ym)}" onchange="${action}"></label></div>`
  }
  function readFields(id){
    return {g:+$('xg'+id).value,k:$('xk'+id).value,ym:$('xm'+id).value}
  }
  function classifyBatch(){
    const seen=new Set(),first=new Map()
    function mark(x,hash){
      const key=[x.g,x.k,hash].join('/'),keyMonth=key+'/'+x.ym
      const duplicate=seen.has(keyMonth),different=first.has(key)&&first.get(key)!==x.ym
      if(!first.has(key))first.set(key,x.ym)
      seen.add(keyMonth)
      return {duplicate,different}
    }
    for(const [id,r] of Object.entries(db.excel)){
      const hash=(records.get(id)||ExcelLinks.rows.get(id))?.hash
      if(hash)mark(r,hash)
    }
    for(const x of staged)if(!x.error)Object.assign(x,mark(x,x.hash))
    return staged.filter(x=>!x.error&&validYm(x.ym)&&!x.duplicate)
  }
  function warnings(x){
    const a=[...x.warnings]
    if(x.confidence==='low')a.push('분류를 직접 확인해 주세요.')
    if(!validYm(x.ym))a.push('유효한 귀속월을 선택하세요.')
    if(x.duplicate)return ['이미 같은 자료가 있어 건너뜁니다.']
    if(!isBook(x.k)&&x.different)a.push('다른 달에 등록한 자료와 파일 내용이 같습니다.')
    return a
  }
  function preview(){
    if(!staged.length)return ''
    const usable=classifyBatch()
    const pages=Math.ceil(staged.length/pageSize)
    page=Math.min(page,pages-1)
    const start=page*pageSize,errors=staged.filter(x=>x.error).length
    return `<section class="xl-box xl-preview" id="xl-preview"><div class="bar"><h3 class="grow">분류 확인 · ${staged.length}개</h3>
      <button onclick="ExcelInbox.discard()">모두 취소</button></div>
      <p>업무와 귀속월을 확인한 뒤 일정에 반영하세요. 같은 사업장·월·종류의 입금 장부는 마지막 등록본으로 대조합니다.</p>
      ${pages>1?`<div class="bar"><small class="grow">전체 ${staged.length}개 중 ${start+1}–${Math.min(start+pageSize,staged.length)}개 표시 · 열기 실패 ${errors}개</small>
        <button onclick="ExcelInbox.movePage(-1)" ${page?'':'disabled'}>이전</button>${page+1}/${pages}<button onclick="ExcelInbox.movePage(1)" ${page+1<pages?'':'disabled'}>다음</button></div>
        <p>한 번 누르면 모든 페이지의 새 자료 ${usable.length}개가 등록됩니다.</p>`:''}
      ${staged.slice(start,start+pageSize).map((x,n)=>{const i=start+n;return `<div class="xl-stage">
        <div class="bar"><strong class="grow">${esc(x.file.name)}</strong>${x.sheets?`<small>${x.sheets}개 시트</small>`:''}<button onclick="ExcelInbox.discard(${i})">제외</button></div>
        ${x.error?`<small class="late">${esc(x.error)}</small>`:fields(x,i,`ExcelInbox.change(${i})`)+`<div id="xw${i}">${hint(x,i)}</div>`}
      </div>`}).join('')}
      <div class="bar xl-action"><span class="grow">새 자료 ${usable.length}개</span>
      <button class="primary" ${!usable.length||staged.some(x=>!x.error&&!validYm(x.ym))?'disabled':''} onclick="ExcelInbox.apply()">등록하고 일정에 반영</button></div></section>`
  }
  function hint(x,i){
    const list=warnings(x,i)
    const def=SheetPlan.profiles[SheetPlan.codeFor(x.k)]
    return `<small class="accent">${esc(def[0])} · ${def[2]?`결재 ${def[3]?'다음 달':'해당 월'} ${def[2]}일 기준`:'자료 점검'}</small>`+
      list.map(w=>`<small class="xl-warn">${esc(w)}</small>`).join('')
  }
  function change(i){
    Object.assign(staged[i],readFields(i))
    $('xl-preview').outerHTML=preview()
  }
  function movePage(step){page=Math.max(0,page+step);$('xl-preview').outerHTML=preview()}
  function discard(i){if(!busy){if(i===undefined)staged.length=0;else staged.splice(i,1);message='';render()}}
  function viewBox(){
    return `<section class="xl-box xl-inbox">
      <div id="xl-drop" class="xl-drop" ondragover="event.preventDefault();this.classList.add('xl-drag')" ondragleave="this.classList.remove('xl-drag')" ondrop="event.preventDefault();this.classList.remove('xl-drag');ExcelInbox.drop(event.dataTransfer)">
        <div class="xl-fileicon" aria-hidden="true">X</div><div class="grow"><h3>별도 자료 등록 · 사본</h3>
        <p>한 번만 쓸 참고 자료를 넣으세요. 원본 자동 저장은 위의 업무 폴더 연결을 사용하세요.</p></div>
        <input hidden type="file" accept=".xls,.xlsx,.xlsm" multiple id="xl-files" onchange="ExcelInbox.scan(this.files)">
        <button class="primary" ${busy?'disabled':''} onclick="$('xl-files').click()">＋ 파일 선택</button>
      </div>
      <small class="xl-private">엑셀 사본·파일명·대조 내역은 이 브라우저에만 보관합니다. 사업장·자료 종류·귀속월·일정·확인 상태는 공개 앱에서 공유됩니다. 공용 PC에서는 사용 후 기기 자료를 지워 주세요.</small>
      <div role="status" id="xl-status" class="${failed?'late':'accent'}">${esc(busy||message)}</div>
      ${!available?'<p class="late">이 브라우저에서 사이트 저장소를 사용할 수 없습니다. 저장 권한을 확인하세요.</p>':''}</section>${busy?'':preview()}`
  }
  async function drop(data){
    if(busy)return
    const files=[...data.files],items=[...data.items].filter(i=>i.kind==='file')
    const entries=items.map(i=>i.webkitGetAsEntry?.()).filter(Boolean)
    if(!entries.some(e=>e.isDirectory))return scan(files)
    if(items.length===1&&items[0].getAsFileSystemHandle&&window.showDirectoryPicker){
      const handle=await items[0].getAsFileSystemHandle().catch(()=>null)
      if(handle?.kind==='directory'){
        const allowed=await handle.requestPermission({mode:'readwrite'}).catch(()=>'denied')
        if(allowed==='granted')return ExcelFolder.rescan(handle)
        alert('업무 폴더 전체 등록을 눌러 읽기·쓰기 권한을 허용하세요.');return
      }
    }
    const found=[]
    try{
      setBusy('하위 폴더까지 엑셀 파일을 찾는 중입니다…')
      for(const entry of entries){
        if(entry.isDirectory){
          const reader=entry.createReader()
          while(true){
            const chunk=await new Promise((resolve,reject)=>reader.readEntries(resolve,reject))
            if(!chunk.length)break
            entries.push(...chunk)
          }
        }else if(/\.xls[xm]?$/i.test(entry.name))found.push(await new Promise((resolve,reject)=>entry.file(resolve,reject)))
      }
    }catch{message='폴더를 읽지 못했습니다. 업무 폴더 전체 등록을 사용하세요.';failed=true;return}
    finally{setBusy('');render()}
    return scan(found,true)
  }
  async function scan(fileList,folder=false){
    if(busy)return
    const files=Array.from(fileList).filter(f=>!f.name.startsWith('~$')&&(!folder||/\.xls[xm]?$/i.test(f.name)))
    const ym=selected.slice(0,7)
    if(!files.length){message='등록 가능한 엑셀 파일이 없습니다.';failed=true;render();return}
    if(!staged.length)page=0
    failed=false;setBusy('파일을 확인하고 있습니다…');render()
    await initial
    const out=[]
    let next=0,count=0
    async function analyze(){
      const reader=ExcelLinks.workerPool()
      try{
        while(next<files.length){
          const i=next++,file=files[i]
          try{
            if(!/\.xls[xm]?$/i.test(file.name))throw Error('XLS, XLSX, XLSM 파일만 지원합니다.')
            if(file.size>32*1024*1024)throw Error('지원하는 파일 크기는 32MB까지입니다.')
            const r=await reader.run({file,path:file.webkitRelativePath||file.name,action:'scan',ym})
            out[i]={...r,file,k:r.kind}
          }catch(err){out[i]={file,error:err.message}}
          setBusy(`이 기기에서 분석 중 · ${++count} / ${files.length}`)
          if($('xl-status'))$('xl-status').textContent=busy
        }
      }finally{reader.close()}
    }
    await Promise.all([analyze(),analyze()])
    for(const item of out)staged.push(item)
    setBusy('');message='분석 완료 · 아래에서 분류를 확인하세요.'
    if(view===6)render()
  }
  function activate(x){
    const key=keyFor(x)
    const old=db.xplan[key]
    if(!old)db.xplan[key]=defaults(key)
    else if(old.hidden)db.xplan[key]={...old,hidden:false}
    return key
  }
  async function apply(){
    if(busy)return
    await initial
    const batch=classifyBatch()
    if(!batch.length)return
    let at=Math.max(Date.now(),...Object.values(db.excel).map(r=>r.at+1))
    const inserts=batch.map(x=>{
      const w=warnings(x),id=uid()
      const meta={k:x.k,g:x.g,ym:x.ym,at:at++,s:w.length?'review':'ok'}
      return {id,meta,local:{file:x.file,name:x.file.name,hash:x.hash,warnings:w,sheets:x.sheets}}
    })
    const copy={...db,excel:{...db.excel},xplan:{...db.xplan}}
    for(const x of inserts){
      copy.excel[x.id]=x.meta
      const key=keyFor(x.meta)
      copy.xplan[key]??=defaults(key)
    }
    if(new Blob([JSON.stringify(copy)]).size>1450000||!validBackup(copy)){
      failed=true;message='공유 일정의 저장 공간 또는 분류를 확인하세요. PC 폴더 전체 등록은 공유 저장 공간을 사용하지 않습니다.';render();return
    }
    setBusy('이 기기에 저장하고 있습니다…');failed=false;render()
    try{
      await commit(inserts.map(x=>[x.id,x.local]))
      const keys=new Set()
      for(const {id,meta} of inserts){db.excel[id]=meta;keys.add(activate(meta))}
      const ignored=staged.length-inserts.length
      staged.length=0
      const first=inserts[0].meta
      if(view===6){
        const ym=selected.slice(0,7)
        if(!inserts.some(x=>x.meta.ym===ym))selected=first.ym+'-01'
        group=-1
      }
      save()
      let matched=0
      for(const key of keys)if(SheetPlan.split(key).code==='deposits'&&inspect(key).pair){
        if(await calculate(key))matched++
      }
      const summary=[...new Set(inserts.map(({meta:r})=>r.ym))].sort()
      message=`${inserts.length}개 등록 · ${keys.size}개 업무에 반영${matched?' · 입금 대조 '+matched+'건 실행':''}${ignored?' · 중복 또는 읽지 못한 파일 '+ignored+'개 제외':''} · ${summary.join(', ')}`
      if(failed)message+=' · 일부 대조를 마치지 못했습니다. 해당 월의 자료를 확인하세요.'
    }catch{
      failed=true;message='저장하지 못했습니다. 브라우저의 남은 저장 공간과 사이트 권한을 확인하세요.'
    }finally{setBusy('');render()}
  }
  async function calculate(key){
    const a=inspect(key)
    if(!a.pair)return false
    setBusy(`${a.ym} 입금 자료를 대조하고 있습니다…`);render()
    try{
      const files={}
      for(const [i,id] of a.sources.entries()){
        if(!id)continue
        const file=(await ExcelLinks.read(id))?.file
        if(!file){failed=true;message='다른 기기에서 등록한 장부입니다. 이 기기에서 사용할 원장과 병원비 장부를 함께 등록하세요.';return false}
        files[['bank','receipt','cash'][i]]=file
      }
      const results=await run({action:'match',files,ym:a.ym})
      const scoped=results.filter(x=>!x.focus.reason)
      const missing=results.some(x=>x.focus.reason&&!x.all.lo)
      const s=!scoped.length||missing?'fail':scoped.some(x=>x.focus.diff.length)?'review':'ok'
      if(!db.xplan[key]||inspect(key).sources.join()!==a.sources.join())return false
      const id=uid()
      await commit([[id,{results}]],a.result?[a.result.id]:[])
      db.xmatch[a.bucket]={id,src:a.sources,s}
      save()
      return true
    }catch{failed=true;message='대조할 수 없습니다. 이 기기의 원본과 장부 형식을 확인하세요.';return false}
  }
  async function recalc(key){
    if(busy)return
    failed=false;message=''
    try{if(await calculate(key))message='대조 완료 · 아래에서 기간과 차이 행을 확인하세요.'}
    finally{setBusy('');render()}
  }
  function editDoc(id){
    if(busy)return
    const r=db.excel[id],info=ExcelLinks.rows.get(id)||records.get(id)
    show('자료 정보',`<h3>${esc(info?.name||'다른 기기에서 등록한 자료')}</h3>
      ${info?.warnings?.map(w=>`<p class="xl-warn">${esc(w)}</p>`).join('')||''}
      <form id="xl-doc-edit">${fields(r,'edit','')}
      <label><input type="checkbox" id="xl-reviewed" ${r.s==='ok'?'checked':''}> 귀속월과 자료 내용을 확인했습니다</label>
      <p>분류를 바꾸면 이전 업무에서는 미등록으로 표시될 수 있습니다. 기존 업무가 필요 없으면 해당 업무의 일정 연결을 해제하세요.</p>
      <div class="bar"><button type="button" class="late" id="xl-delete">등록 삭제</button><span class="grow"></span><button class="primary">저장</button></div></form>`)
    $('xl-doc-edit').onsubmit=async ev=>{
      ev.preventDefault()
      const fields=readFields('edit')
      if(!validYm(fields.ym))return alert('귀속월을 확인하세요.')
      const updated={...r,...fields,s:$('xl-reviewed').checked?'ok':'review'}
      const moved=keyFor(r)!==keyFor(updated)||r.k!==updated.k
      db.excel[id]=updated
      const key=activate(updated)
      if(moved){selected=updated.ym+'-01';group=-1}
      save()
      if(moved&&isBook(updated.k)&&inspect(key).pair)await recalc(key)
    }
    $('xl-delete').onclick=async()=>{
      if(!confirm('모든 기기에서 이 등록 상태를 삭제할까요? 이 기기에서 연결된 임시 입력도 삭제됩니다. 원본 엑셀은 그대로 유지됩니다.'))return
      const old=db.xmatch[r.ym+':'+r.g]
      const ids=[id]
      if(old?.src.includes(id)){ids.push(old.id);delete db.xmatch[r.ym+':'+r.g]}
      delete db.excel[id];save()
      try{await commit([],ids)}catch{alert('이 기기 자료는 브라우저 설정에서 삭제해 주세요.')}
      const key=keyFor(r)
      if(isBook(r.k)&&db.xplan[key]&&inspect(key).pair)await recalc(key)
    }
  }
  async function clear(){
    if(busy||!confirm('이 브라우저에서 폴더 연결, 엑셀 사본·백업·대조 내역과 임시 입력을 지울까요? PC의 엑셀 파일과 공유 일정은 유지됩니다.'))return
    try{await ExcelLinks.clear();await SheetStore.clear();staged.length=0;message='기기에 저장된 자료를 지웠습니다.';failed=false;render()}
    catch{alert('브라우저 설정에서 사이트 데이터를 확인하세요.')}
  }
  async function attach({id,k,g,ym,s}){
    const meta={k,g,ym,s,at:Date.now()}
    const key=keyFor(meta),copy={...db,excel:{...db.excel,[id]:meta},xplan:{...db.xplan,[key]:db.xplan[key]||defaults(key)}}
    if(!validBackup(copy)||new Blob([JSON.stringify(copy)]).size>1450000)return alert('일정 등록 한도를 확인하세요.')
    db.excel[id]=meta;activate(meta);selected=ym+'-01';group=-1;save()
    if(isBook(k)&&inspect(key).pair)await recalc(key)
  }
  return {viewBox,scan,drop,movePage,discard,change,apply,editDoc,recalc,clear,attach,get pending(){return staged.length},get busy(){return !!busy}}
})()
