// Only the user-selected directory handle is remembered here. File access
// remains on this PC. The local index and edit history live in ExcelLinks.
const ExcelFolder=(()=>{
  const supported=typeof window.showDirectoryPicker==='function'
  const mode={mode:'readwrite'}
  const size=35
  let dbp,folder,picker,files=[],warning='',progress='',permitted=false,initializing=supported
  let pending=null,pendingRoot=null,changing=false,indexed=false
  function saved(value){
    dbp ||= new Promise((resolve,reject)=>{
      const r=indexedDB.open('ckpark-excel-directory',1)
      r.onupgradeneeded=()=>r.result.createObjectStore('root')
      r.onerror=()=>reject(r.error)
      r.onsuccess=()=>resolve(r.result)
    })
    return dbp.then(db=>new Promise((resolve,reject)=>{
      const read=value===undefined
      const tx=db.transaction('root',read?'readonly':'readwrite'),s=tx.objectStore('root')
      const req=read?s.get('folder'):value?s.put(value,'folder'):s.delete('folder')
      tx.oncomplete=()=>resolve(read?req.result:undefined)
      tx.onabort=()=>reject(tx.error)
    }))
  }
  function update(){
    if(typeof StartGuide!=='undefined')StartGuide.update()
    const slot=$('xf-panel')
    if(slot){
      const message=$('xl-index-progress')
      slot.outerHTML=panel()
      if(message&&$('xl-index-progress'))$('xl-index-progress').replaceWith(message)
    }
  }
  function status(msg){
    progress=msg
    if(typeof StartGuide!=='undefined')StartGuide.update()
    if($('xf-status'))$('xf-status').textContent=msg
  }
  async function allowed(handle){
    try{return await handle.queryPermission(mode)==='granted'}
    catch{return false}
  }
  const ready=supported?saved().then(async h=>{
    folder=h||null
    permitted=!!h&&await allowed(h)
  }).catch(()=>{
    warning='폴더 기억이 제한되어 있습니다. 이 브라우저의 저장 권한을 확인하세요.'
  }).finally(()=>{initializing=false;update()}):Promise.resolve()
  async function root(){
    await ready
    const h=folder
    if(!h||changing)return null
    const granted=await allowed(h)
    if(h!==folder||changing)return null
    if(permitted!==granted){permitted=granted;update()}
    return granted?h:null
  }
  const count=n=>n.toLocaleString('ko-KR')+'개'
  const problems=()=>ExcelLinks.problems?.()||[]
  const issueCount=list=>list.reduce((n,x)=>n+x.count,0)
  function issues(){
    const list=problems(),total=issueCount(list)
    if(!total)return ''
    const disabled=initializing||changing||pending?'disabled':''
    return `<div class="xf-issue-head">
      <button type="button" id="xf-show-issues" data-issue="all-issues" onclick="ExcelFolder.browse(this.dataset.issue)" ${disabled}>
        <strong>열기 제한 ${count(total)}</strong> <span>원인별로 보기 ›</span>
      </button>
      <button type="button" class="xl-outline" id="xf-retry" onclick="ExcelLinks.retryErrors()" ${disabled}>다시 확인</button>
    </div>
    <div class="xf-causes" role="group" aria-label="원인별 파일 보기">${list.map(r=>
      `<button type="button" data-issue="${esc(r.code)}" title="${esc(r.help)}" onclick="ExcelFolder.browse(this.dataset.issue)" ${disabled}>${esc(r.label)} <b>${count(r.count)}</b></button>`
    ).join('')}</div>`
  }
  function panel(){
    if(!supported)return `<section id="xf-panel" class="xl-box"><strong>업무 폴더 전체 등록</strong>
      <small>하위 폴더까지 한 번에 사본을 등록합니다. 원본 자동 저장에는 PC용 Chrome 또는 Edge를 이용하세요.</small>
      <input hidden type="file" multiple webkitdirectory id="xl-folder" onchange="ExcelInbox.scan(this.files,true)">
      <button class="primary" onclick="$('xl-folder').click()">폴더 선택</button><div id="xl-index-progress"></div><div id="xf-issues"></div></section>`
    const disabled=(initializing||changing||pending)?'disabled':''
    return `<section id="xf-panel" class="xl-box" ondragover="event.preventDefault()" ondrop="event.preventDefault();ExcelInbox.drop(event.dataTransfer)">
      <div class="bar"><div class="grow"><h3>PC 엑셀 자동 저장${folder?` <span class="xl-chip xl-ok">${esc(folder.name)}</span>`:''}</h3>
        <small>${folder&&!permitted?'폴더를 다시 열 수 있게 읽기·쓰기를 허용하세요.':'최상위 폴더만 선택하면 모든 하위 폴더의 엑셀 파일을 한 번에 등록합니다. 새 파일도 자동으로 찾습니다.'}</small>
      </div>
      <div class="bar">${folder?`<button class="primary" id="xf-browse" onclick="ExcelFolder.browse()" ${disabled}>${permitted?'폴더 파일 보기':'권한 다시 허용'}</button>
        ${permitted?`<button class="xl-outline" id="xf-refresh" onclick="ExcelFolder.refresh()" ${disabled}>새로고침</button>`:''}`:''}
      <button class="${folder?'xl-outline':'primary'}" id="xf-open" onclick="ExcelFolder.open()" ${disabled}>${folder?'폴더 변경':'업무 폴더 전체 등록'}</button>
      ${folder?`<button id="xf-forget" onclick="ExcelFolder.forget()" ${disabled}>연결 해제</button>`:`<button class="xl-outline" id="xf-files" onclick="ExcelLinks.pick()" ${disabled}>파일 바로 연결</button>`}</div></div>
      <small>원본과 파일명은 회사 PC에만 보관합니다. 연결한 파일에 입력을 자동 저장하고 변경 전 사본을 백업합니다.</small>
      <button type="button" class="xl-outline" onclick="StartGuide.show()">오늘 실행 · 처음 사용 길잡이로 이동 ›</button>
      <small id="xf-status" role="status">${esc(progress)}</small>
      ${warning?`<small class="xl-warn" role="status">${esc(warning)}</small>`:''}
      <div id="xl-index-progress">${esc(ExcelLinks.notice||'')}</div>
      <div id="xf-issues">${issues()}</div>
    </section>`
  }
  function close(){
    const old=picker
    picker=null
    if(old){clearInterval(old.timer);old.dialog.close();old.dialog.remove()}
  }
  async function forget(opts={}){
    await ready
    if(!folder)return
    if(opts!==false&&opts.confirm!==false&&!confirm('업무 폴더 연결을 해제할까요? PC에 있는 파일은 그대로 유지됩니다.'))return
    close()
    changing=true
    update()
    try{
      if(pending)await pending
      await ExcelLinks.unlinkFolder()
      folder=null;files=[];indexed=false;permitted=false;warning=''
      status('')
      if($('xl-index-progress'))$('xl-index-progress').replaceChildren()
      await saved(null)
    }catch{warning='폴더 연결 정보를 지우지 못했습니다. 브라우저의 사이트 권한을 확인하세요.'}
    finally{changing=false;update()}
  }
  async function open(){
    if(!supported||pending||changing||initializing)return
    let handle
    try{handle=await window.showDirectoryPicker({id:'ckpark-excel',mode:'readwrite'})}
    catch(e){
      if(e.name!=='AbortError')alert('폴더를 연결하지 못했습니다. 업무 폴더를 선택하고 읽기·쓰기 권한을 확인하세요.')
      return
    }
    return rescan(handle)
  }
  async function resume(){
    const h=folder
    if(!h||changing)return null
    try{
      permitted=await h.requestPermission(mode)==='granted'
    }catch{permitted=false}
    if(folder!==h)return null
    update()
    if(!permitted){
      status('브라우저의 사이트 설정에서 폴더 접근을 허용하거나 폴더를 다시 선택하세요.')
      return null
    }
    return h
  }
  async function refresh(){
    const h=await resume()
    if(h)return rescan(h)
  }
  async function rescan(h){
    await ready
    if(!h||changing)return false
    while(pending){
      if(pendingRoot===h)return pending
      if(h===folder)return false
      await pending
      if(changing)return false
    }
    pendingRoot=h
    pending=scan(h).catch(async()=>{
      if(folder===h)permitted=await allowed(h)
      warning='폴더를 읽지 못했습니다. 파일 위치와 접근 권한을 확인한 후 다시 시도하세요.'
      status('')
      return false
    }).finally(()=>{pending=null;pendingRoot=null;update()})
    update()
    return pending
  }
  async function scan(h){
    if(!await allowed(h))throw Error('permission')
    const incoming=[],todo=[{dir:h,prefix:''}]
    let next=0,errors=0
    status('하위 폴더에서 엑셀 파일을 찾고 있습니다…')
    while(next<todo.length){
      const {dir,prefix}=todo[next++]
      try{
        for await(const [name,handle] of dir.entries()){
          if(changing)return false
          const path=prefix+name
          if(handle.kind==='directory')todo.push({dir:handle,prefix:path+'/'})
          else if(handle.kind==='file'&&/\.xls[xmb]?$/i.test(name)&&!name.startsWith('~$')){
            incoming.push({dir,handle,rootName:h.name,path})
            if(incoming.length%100===0)status(`엑셀 파일을 찾고 있습니다 · ${incoming.length.toLocaleString()}개 발견`)
          }
        }
      }catch(e){
        if(dir===h)throw e
        errors++
      }
    }
    if(changing)return false
    if(errors&&!incoming.length)throw Error('permission')
    const switched=folder&&folder!==h&&!await h.isSameEntry(folder)
    if(switched&&!confirm(`업무 폴더를 ${folder.name}에서 ${h.name}(으)로 바꿀까요? 이전 폴더 연결이 해제되며 PC 파일은 그대로 유지됩니다.`)){
      status('')
      return false
    }
    if(changing)return false
    warning=errors?`읽지 못한 하위 폴더 ${errors}개가 있습니다. 접근 권한을 확인하세요.`:''
    if(switched){
      await ExcelLinks.unlinkFolder()
      files=[];indexed=false
      if($('xl-index-progress'))$('xl-index-progress').replaceChildren()
    }
    if(folder!==h){
      try{await saved(h)}
      catch{
        if(switched)await saved(null).catch(()=>{})
        warning='현재 창에서만 이 폴더를 사용할 수 있습니다. 브라우저의 저장 권한을 확인하세요.'
      }
    }
    folder=h;permitted=true
    await ExcelLinks.indexFolder(h,incoming,{partial:!!errors})
    files=incoming;indexed=true
    status(files.length?`하위 폴더 포함 총 ${files.length.toLocaleString()}개 등록`:'이 폴더에는 XLS · XLSX · XLSM · XLSB 파일이 없습니다.')
    if(picker)showList()
    return true
  }
  const norm=v=>v.normalize('NFKC').toLowerCase().replace(/\s+/g,'')
  function period(path){
    const text=norm(path)
    const explicit=[...text.matchAll(/(?:^|[^\d])((?:19|20)?\d\d)[./년_-]+(1[0-2]|0?[1-9])(?:월|(?!\d))/g)].at(-1)
    if(explicit)return (explicit[1].length===2?'20':'')+explicit[1]+'-'+explicit[2].padStart(2,'0')
    const compact=[...text.matchAll(/(?:^|[^\d])((?:19|20)\d\d)(1[0-2]|0[1-9])(?:\d\d)?(?!\d)/g)].at(-1)
    if(compact)return compact[1]+'-'+compact[2]
    const month=[...text.matchAll(/(?:^|[^\d])(1[0-2]|0?[1-9])월/g)].at(-1)?.[1]
    const year=[...text.matchAll(/(?:^|[^\d])((?:19|20)\d\d)(?!\d)/g)].at(-1)?.[1]
    return month?(year||'')+'-'+month.padStart(2,'0'):''
  }
  async function browse(reason=''){
    if(!folder)return open()
    const h=await resume()
    if(!h)return
    if(!indexed&&!await rescan(h))return
    if(folder!==h||!indexed)return
    close()
    const dialog=document.createElement('dialog')
    dialog.id='xf-picker'
    dialog.setAttribute('aria-labelledby','xf-heading')
    picker={dialog,page:0}
    dialog.innerHTML=`<div class="bar xf-head"><div class="grow"><small>회사 PC · 업무 폴더</small>
      <h2 id="xf-heading">${esc(folder.name)}</h2></div><button id="xf-close" aria-label="폴더 닫기">닫기 ✕</button></div>
      <div class="xf-filters"><label>파일·폴더 검색<input type="search" id="xf-query" autocomplete="off" placeholder="예) 상가 관리비"></label>
        <label>경로에 표시된 월<input type="month" id="xf-month"></label>
        <label>열기 상태<select id="xf-issue"></select></label></div>
      <div class="xf-meta"><small id="xf-count" role="status"></small>
        <button id="xf-reset" class="xl-outline">필터 초기화</button></div>
      <div id="xf-list"></div>
      <div class="bar xf-bottom"><span class="grow"></span><button id="xf-prev" class="xl-outline">이전</button><span id="xf-page"></span>
        <button id="xf-next" class="xl-outline">다음</button></div>`
    document.body.append(dialog)
    dialog.oncancel=e=>{e.preventDefault();close()}
    $('xf-close').onclick=close
    $('xf-query').oninput=()=>filter()
    $('xf-month').onchange=()=>filter()
    $('xf-issue').onchange=()=>filter()
    $('xf-reset').onclick=()=>{$('xf-query').value='';$('xf-month').value='';$('xf-issue').value='';filter()}
    $('xf-prev').onclick=()=>{picker.page--;page()}
    $('xf-next').onclick=()=>{picker.page++;page()}
    dialog.showModal()
    issueOptions(reason)
    showList()
    picker.timer=setInterval(()=>{
      if(!picker)return
      issueOptions()
      if($('xf-issue').value)filter(true)
      else describe()
    },2000)
    $('xf-query').focus()
  }
  function issueOptions(reason=$('xf-issue').value){
    const select=$('xf-issue'),list=problems(),total=issueCount(list)
    const options=[['','전체 파일'],['all-issues','열기 제한 전체 · '+count(total)],...list.map(x=>[x.code,x.label+' · '+count(x.count)])]
    // Keep a selected reason at zero if a recheck resolved its last error.
    // Returning to the full list automatically would be misleading.
    if(reason&&!options.some(([k])=>k===reason)){
      const previous=select.selectedOptions[0]?.textContent.split(' · ')[0]
      options.push([reason,(previous||'확인한 항목')+' · 0개'])
    }
    const signature=JSON.stringify(options)
    if(picker.optionSignature===signature)return
    picker.optionSignature=signature
    select.innerHTML=options.map(([k,label])=>`<option value="${esc(k)}">${esc(label)}</option>`).join('')
    select.value=reason
  }
  function showList(){
    const center=selected.slice(0,7)
    const distance=ym=>ym.length===7?Math.abs((+ym.slice(0,4)-Number(center.slice(0,4)))*12+Number(ym.slice(-2))-Number(center.slice(-2))):ym&&center.endsWith(ym)?0:Infinity
    const collator=new Intl.Collator('ko',{numeric:true,sensitivity:'base'})
    picker.rows=files.map(({path,handle})=>{
      const ym=period(path)
      return {path,ym,name:handle.name,prefix:path.slice(0,-handle.name.length),search:norm(path),rank:distance(ym)}
    }).sort((a,b)=>a.rank-b.rank||collator.compare(a.path,b.path))
    filter()
  }
  function filter(keepPage=false){
    const query=$('xf-query').value.trim().split(/\s+/).map(norm)
    const ym=$('xf-month').value,reason=$('xf-issue').value
    const matches=picker.rows.filter(r=>{
      if(ym&&r.ym!==ym&&r.ym!==ym.slice(-3)||!query.every(q=>r.search.includes(q)))return false
      if(!reason)return true
      const problem=ExcelLinks.problem?.(folder.name,r.path)
      return reason==='all-issues'?!!problem:problem?.code===reason
    })
    if(keepPage&&matches.length===picker.matches?.length&&matches.every((r,i)=>r===picker.matches[i])){
      describe()
      return
    }
    picker.page=keepPage?Math.min(picker.page,Math.max(0,Math.ceil(matches.length/size)-1)):0
    picker.matches=matches
    page()
  }
  function describe(){
    if(!picker)return
    const {visible}=picker
    $('xf-list').querySelectorAll('[data-desc]').forEach(el=>{
      const {path,name}=visible[+el.dataset.desc],problem=ExcelLinks.problem?.(folder.name,path)
      const row=el.closest('.xf-doc'),button=row.querySelector('[data-xf]')
      const text=problem?.label||ExcelLinks.describe(folder.name,path)||'분류 중'
      const help=problem?.help||''
      if(el.textContent===text&&row.querySelector('.xf-help').textContent===help&&row.classList.contains('xf-limited')===!!problem)return
      row.classList.toggle('xf-limited',!!problem)
      el.textContent=text
      row.querySelector('.xf-help').textContent=help
      button.textContent=problem?'파일 정보':'열기'
      button.setAttribute('aria-label',name+' '+button.textContent)
    })
  }
  function page(){
    const {matches,rows,page:at}=picker
    const pages=Math.max(1,Math.ceil(matches.length/size))
    const visible=picker.visible=matches.slice(at*size,(at+1)*size)
    const list=$('xf-list')
    list.innerHTML=visible.map((r,i)=>`<div class="xf-doc"><div class="grow"><strong>${esc(r.name)}</strong><small>${esc(r.prefix||'최상위 폴더')}</small>
      <small data-desc="${i}"></small><small class="xf-help"></small></div><button class="xl-outline" data-xf="${i}" aria-label="${esc(r.name)} 열기">열기</button></div>`).join('')||'<p>조건에 맞는 파일이 없습니다. 필터를 초기화하면 전체 목록을 볼 수 있습니다.</p>'
    list.scrollTop=0
    describe()
    $('xf-count').textContent=`${matches.length.toLocaleString()}개 / 전체 ${rows.length.toLocaleString()}개 · ${selected.slice(0,7)}에 가까운 순`
    $('xf-prev').disabled=!at
    $('xf-next').disabled=at+1>=pages
    $('xf-page').textContent=`${at+1} / ${pages}쪽`
    list.querySelectorAll('[data-xf]').forEach(button=>button.onclick=async()=>{
      const path=visible[+button.dataset.xf].path
      close()
      try{await ExcelLinks.openPath(folder.name,path)}
      catch{alert('연결한 파일을 열 수 없습니다. 파일 위치와 접근 권한을 확인하세요.')}
    })
  }
  const state=()=>({name:folder?.name,permitted,initializing,warning,progress,busy:!!pending||changing})
  return {panel,issues,open,browse,forget,refresh,root,rescan,state}
})()
