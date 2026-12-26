// Only document IDs from the shared workspace are used for lookup. Names, drafts,
// source selections and cell values never go through save() or the D1 API.
const FormStudio=(()=>{
  const specs={
    payroll:{title:'급여 검산',hint:'근태·지급·공제 확인',site:2,target:['payroll'],refs:['payroll','attendance','staff','transfer','insurance'],
      tip:'급여대장을 선택한 뒤 같은 귀속월의 근태, 입퇴사, 이체명단을 연결하세요. 급여 확정과 지급은 담당자가 별도로 확인합니다.'},
    transfer:{title:'이체명단 작성',hint:'급여대장과 실수령액 대조',site:2,target:['transfer'],refs:['payroll','staff','attendance','insurance'],
      tip:'은행 이체명단과 급여대장을 선택하세요. 일치하는 사람의 금액만 대조하며 이체를 실행하지 않습니다.'},
    pension:{title:'퇴직연금',hint:'가입 명단과 부담금 대조',site:1,target:['pension'],refs:['pension','staff','payroll','transfer','insurance'],
      tip:'은행용 또는 명단 확인용 양식을 지정하고 대응하는 연금 자료를 선택하세요. 납입 여부는 별도로 확인합니다.'},
    tax:{title:'원천세 자료',hint:'귀속월·공제·표지 검산',site:2,target:['tax'],refs:['payroll','carePay','staff','transfer','insurance','tax','pension'],
      tip:'신고일과 구분해 소득의 귀속월을 지정하세요. 원천세 표지와 급여대장을 연결하고 실제 신고 전 확정본과 대조하세요.'},
    fees:{title:'상가 관리비',hint:'총괄표와 명세서 검산',site:1,target:['feeTotal','feeDetail'],refs:['feeTotal','feeDetail'],
      tip:'총괄표와 점포별 명세서 중 수정할 파일을 선택하고, 다른 한 파일을 비교 자료로 지정하세요. 월 전체와 일할 자료는 따로 검산하세요.'},
    ledger:{title:'경리일보',hint:'전일 잔액과 입출금',site:2,target:['ledger'],refs:['receipt','cash','bank','ledger','monthly'],
      tip:'사업장과 작성일을 정하고 입금 장부를 연결하세요. 같은 달의 일별 시트가 없는 경우 기존 양식을 복제합니다.'},
    report:{title:'총무과 일일보고서',hint:'수입·지출·인사·카드',site:2,target:['report'],refs:['ledger','receipt','cash','bank','staff','card','report'],
      tip:'작성일과 같은 날의 경리일보, 입금·현금 장부와 인사·카드 내역을 연결해 보고할 항목을 제안받으세요.'},
    care:{title:'간병비 정산',hint:'근무일·수당·공제',site:2,target:['carePay','careWork'],refs:['carePay','careWork'],
      tip:'지급내역서나 사업소득 신고용 간병비 정산표를 양식으로 사용합니다. 인별 근무일과 병실별 환산 인원은 따로 확인하세요.'},
    card:{title:'법인카드 정산',hint:'청구·사용처·증빙',site:2,target:['card'],refs:['card','report'],
      tip:'청구월 사용내역서를 선택하세요. 청구 원장과 이용일이 속한 달의 일일보고서를 참고 자료로 연결합니다.'}
  }
  const {kinds}=SheetPlan
  const codeFor=kind=>Object.keys(specs).find(k=>specs[k].target.includes(kind))
  const options=(list,v)=>list.map(([k,s])=>`<option value="${esc(k)}"${v===k?' selected':''}>${esc(s)}</option>`).join('')
  const inDevice=()=>Object.entries(db.excel).filter(([id])=>SheetStore.records.has(id)).map(([id,r])=>({...r,id,name:SheetStore.records.get(id).name})).sort((a,b)=>b.at-a.at)
  let session
  function panel(){
    return `<section class="xl-box fs-launch"><div class="bar"><h3 class="grow">양식 작성 · 검산</h3><small>기존 엑셀 양식으로 내려받기</small></div>
    <div class="fs-choices">${['fees','ledger','report','care','card','payroll','transfer','pension','tax'].map(k=>`<button onclick="FormStudio.open('${k}')"><strong>${specs[k].title}</strong><small>${specs[k].hint}</small></button>`).join('')}<button class="fs-package" onclick="ClosingDesk.open()"><strong>회계법인 제출자료</strong><small>결산·부가세·원천세 묶음</small></button></div></section>`
  }
  function link(r){
    const code=codeFor(r.k)
    return code&&SheetStore.records.has(r.id)?btn('작성',`FormStudio.open('${code}','${r.id}')`,'xl-outline'):''
  }
  function links(a){
    const codes={daily:a.g===2?['ledger','report']:['ledger'],closing:['ledger'],fees:['fees'],card:['card'],care:['care'],wages:['payroll','transfer'],insurance:['payroll'],pension:['pension'],withholding:['tax']}[a.code]||[]
    const bundle=['closing','withholding','sales'].includes(a.code)?btn('제출자료 준비',`ClosingDesk.open('${a.key}')`,'accent'):''
    return codes.map(code=>btn(specs[code].title,`FormStudio.open('${code}','','${a.key}')`,'accent')).join('')+bundle
  }
  const dialog=()=>$('writer')
  function stop(){
    session?.grid?.dispose()
    session=null
    dialog().replaceChildren()
    document.body.classList.remove('fs-writing')
  }
  function close(){
    if(session?.busy||session?.grid?.working)return
    if(session?.grid?.dirty&&!confirm('저장하지 않은 입력을 버리고 닫을까요? 계속 작업하려면 취소 후 임시 저장하세요.'))return
    dialog().close()
    stop()
  }
  function dateOf(ym){
    return ym===selected.slice(0,7)?selected:ym+'-01'
  }
  function open(code,id='',plan=''){
    if(ExcelInbox.busy)return
    const meta=db.excel[id]||(plan&&SheetPlan.split(plan))
    const spec=specs[code],docs=inDevice()
    const g=meta?meta.g:group>=0&&docs.some(r=>r.g===group&&spec.target.includes(r.k))?group:spec.site
    session={code,spec,docs,g,day:meta?dateOf(meta.ym):selected,target:id,kind:meta?.k||spec.target[0],extras:[],selected:new Set()}
    $('modal').close()
    dialog().oncancel=e=>{e.preventDefault();close()}
    dialog().showModal()
    document.body.classList.add('fs-writing')
    setup(true)
  }
  const desc=r=>`${r.ym} · ${kinds[r.k]} · ${r.name}`
  function setup(reset=false){
    const s=session,{spec,g,day}=s,ym=day.slice(0,7)
    const docs=[...s.extras,...s.docs].filter(r=>r.g===g)
    const choices=docs.filter(r=>!r.source&&spec.target.includes(r.k)&&/\.xls[xm]?$/i.test(r.name))
    const target=choices.find(r=>r.id===s.target)||spec.target.map(k=>choices.find(r=>r.k===k&&r.ym===ym)).find(Boolean)
    s.target=target?.id||''
    s.kind=target?.k||spec.target[0]
    const refs=docs.filter(r=>r.id!==s.target&&(r.source||spec.refs.includes(r.k)))
    if(reset){
      const direct=new Set(refs.filter(r=>r.source&&s.selected.has(r.id)).map(r=>r.id))
      s.selected=direct
      const seen=new Set()
      for(const r of refs){
        if(r.direct||r.ym!==ym||r.k===s.kind||seen.has(r.k)||r.s==='review')continue
        if(refs.filter(a=>a.k===r.k&&a.ym===ym).length>1)continue
        seen.add(r.k);s.selected.add(r.id)
      }
    }
    const chosen=refs.filter(r=>s.selected.has(r.id))
    s.targetRecord=target;s.references=chosen
    dialog().innerHTML=`<div class="fs-top"><div class="grow"><small>엑셀 자료　/　양식 작성</small><h2>${spec.title}</h2></div>
      <button class="xl-outline" onclick="FormStudio.close()">닫기 ✕</button></div>
      <div class="fs-inner fs-setup">
        <p class="fs-tip">${spec.tip}</p>
        <div class="fs-pair"><label>사업장<select id="fs-site">${options([2,1,3,0].map(i=>[i,groups[i]]),g)}</select></label>
        <label>${['report','ledger'].includes(s.code)?'작성일':'귀속 기준일'}<input type="date" id="fs-day" value="${day}" min="1900-01-01" max="9998-12-31"></label></div>
        <section class="fs-part"><div class="bar"><h3 class="grow">1　작성할 원본 양식</h3><button class="xl-outline" onclick="$('fs-local').click()">PC·휴대폰에서 선택</button></div>
          <input hidden type="file" id="fs-local" accept=".xls,.xlsx,.xlsm">
          <select aria-label="작성할 원본 양식" id="fs-target">${options([['','이 기기에 등록한 양식 선택'],...choices.map(r=>[r.id,desc(r)])],s.target)}</select>
          ${target?.direct&&spec.target.length>1?`<label>양식 종류<select id="fs-kind">${options(spec.target.map(k=>[k,kinds[k]]),s.kind)}</select></label>`:''}
          <p>${target&&target.ym!==ym?'<b class="xl-warn">원본의 등록월이 다릅니다. 작성 기간과 이전 입력값을 확인하세요.</b> ':''}XLSX·XLSM과 Excel 97–2003 XLS의 기존 입력 칸을 지원합니다. 새 날짜 시트 복제에는 XLSX·XLSM 양식이 필요합니다.</p>
        </section>
        <section class="fs-part"><div class="bar"><h3 class="grow">2　참고 자료 · ${chosen.length}개</h3>
          <button class="xl-outline" onclick="$('fs-refs').click()">＋ 자료 선택</button></div>
          <input hidden type="file" id="fs-refs" multiple accept=".xls,.xlsx,.xlsm">
          <p>자동 제안에는 체크한 자료만 사용합니다. 참고할 자료가 없으면 직접 입력할 수 있습니다.</p>
          <div class="fs-ref-list">${refs.sort((a,b)=>Number(s.selected.has(b.id))-Number(s.selected.has(a.id))||Number(b.ym===ym)-Number(a.ym===ym)).map(r=>
            `<div class="fs-ref"><label><input type="checkbox" data-ref="${r.id}" ${s.selected.has(r.id)?'checked':''}>
            <span>${esc(r.name)}<small>${r.ym} · ${kinds[r.k]}${r.s==='review'?' · 검토 필요':''}</small></span></label>
            ${r.source?`<select aria-label="참고 자료 종류" data-kind="${r.id}">${options(spec.refs.map(k=>[k,kinds[k]]),r.k)}</select>`:''}</div>`).join('')||
            `<small>추천 자료　${spec.refs.map(k=>kinds[k]).join(' · ')}</small>`}</div>
        </section>
        <p>여기서 선택한 파일은 이번 작성에만 사용하며 서버에 보내지 않습니다. 다른 기기에도 자료 상태를 표시하려면 엑셀 자료 탭에서 등록하세요.</p>
      </div>
      <div class="fs-bottom"><span class="grow" id="fs-status" role="status">${esc(s.message||'')}</span>
        <button id="fs-start" class="primary" ${target?'':'disabled'}>검산하고 작성하기　→</button></div>`
    $('fs-site').onchange=e=>{s.g=+e.target.value;s.target='';setup(true)}
    $('fs-day').onchange=e=>{if(e.target.value&&e.target.validity.valid){s.day=e.target.value;setup(s.day.slice(0,7)!==ym)}}
    $('fs-target').onchange=e=>{s.target=e.target.value;setup(true)}
    if($('fs-kind'))$('fs-kind').onchange=e=>{target.k=e.target.value;setup(true)}
    $('fs-local').onchange=e=>addFiles([...e.target.files],false)
    $('fs-refs').onchange=e=>addFiles([...e.target.files],true)
    dialog().querySelectorAll('[data-ref]').forEach(node=>node.onchange=()=>{
      const id=node.dataset.ref
      if(node.checked)s.selected.add(id);else s.selected.delete(id)
      setup()
    })
    dialog().querySelectorAll('[data-kind]').forEach(node=>node.onchange=()=>{
      s.extras.find(r=>r.id===node.dataset.kind).k=node.value;setup()
    })
    $('fs-start').onclick=start
  }
  function loading(msg){
    if($('fs-status'))$('fs-status').textContent=msg
    dialog().querySelectorAll('button,input,select').forEach(x=>x.disabled=true)
  }
  async function addFiles(files,source){
    const s=session
    if(s.busy||!files.length)return
    if(files.length>12)return alert('한 번에 12개 이내로 선택하세요.')
    s.busy=true
    try{
      for(const file of files){
        loading('이 기기에서 양식을 확인하고 있습니다…')
        if(file.size>32*1024*1024||!/\.xls[xm]?$/i.test(file.name)||file.name.startsWith('~$'))throw Error('파일 형식과 크기(32MB 이하)를 확인하세요.')
        const info=await SheetStore.run({action:'scan',file,path:file.name,ym:s.day.slice(0,7)})
        const allowed=source?s.spec.refs:s.spec.target
        const k=allowed.includes(info.kind)?info.kind:allowed[0]
        if(source&&s.extras.some(d=>d.g===s.g&&d.hash===info.hash))throw Error('같은 파일을 이미 선택했습니다.')
        const r={id:crypto.randomUUID(),k,g:s.g,file,name:file.name,hash:info.hash,ym:info.ym,siteHint:info.g,source,direct:true}
        s.extras.unshift(r)
        if(source)s.selected.add(r.id)
        else s.target=r.id
        s.message=allowed.includes(info.kind)?'파일을 선택했습니다. 귀속월을 확인하세요.':'자료 종류를 확인한 후 진행하세요.'
      }
    }catch(err){s.message=err.message}
    finally{s.busy=false;setup(!source&&s.references.length===0)}
  }
  async function local(r){
    if(r.direct)return r
    const v=await SheetStore.get(r.id)
    if(!v?.file)throw Error('이 브라우저에 원본이 없습니다. 파일을 다시 선택하세요.')
    return {...r,file:v.file,hash:v.hash}
  }
  async function start(){
    const s=session
    if(s.busy||!s.targetRecord)return
    if(!$('fs-day').value||!$('fs-day').validity.valid)return alert('작성일을 확인하세요.')
    if(s.references.length>12)return alert('참고 자료는 12개 이내로 선택하세요.')
    const conflicts=[s.targetRecord,...s.references].filter(r=>s.g&&r.siteHint&&r.siteHint!==s.g)
    if(conflicts.length&&!confirm('파일에서 추정한 사업장이 '+groups[s.g]+'과 다릅니다.\n'+conflicts.map(r=>groups[r.siteHint]+' 추정 · '+r.name).join('\n')+'\n같은 사업장 자료가 맞는지 확인하셨나요?'))return
    s.busy=true;loading('양식과 자료를 읽어 입력 위치를 찾는 중입니다…')
    try{
      const target=await local(s.targetRecord),refs=[],seen=new Set([target.hash])
      for(const ref of s.references){
        const doc=await local(ref)
        if(seen.has(doc.hash))throw Error('같은 자료가 두 번 선택됐습니다. 중복된 파일을 해제하세요.')
        seen.add(doc.hash)
        refs.push({kind:ref.k,file:doc.file})
      }
      const token=s.targetRecord.direct?target.hash:s.targetRecord.id
      const draftId=['draft',token,s.g,s.kind,s.code,s.day].join(':')
      const saved=await SheetStore.get(draftId).catch(()=>null)
      const draft=saved?.draft&&confirm('이 파일과 작성일에 저장된 임시 입력을 이어서 작성할까요?')?saved:null
      s.grid=new FormGrid(dialog(),()=>{s.grid.dispose();s.grid=null;s.message='';setup()},close)
      await s.grid.open({file:target.file,kind:s.kind,code:s.code,g:s.g,day:s.day,refs,siteConflict:!!conflicts.length},draftId,draft,s.spec.title)
    }catch(err){
      s.grid?.dispose();s.grid=null;s.message=err.message;setup()
    }finally{s.busy=false}
  }
  window.addEventListener('beforeunload',e=>{if(session?.grid?.dirty){e.preventDefault();e.returnValue=true}})
  return {open,close,panel,link,links}
})()
