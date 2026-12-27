// A package is built only from files checked in this dialog. No uploads or D1 writes.
const ClosingDesk=(()=>{
  const {kinds}=SheetPlan
  const modes={closing:'연간 결산',month:'월마감',vat:'부가세',withholding:'원천세'}
  const root=()=>$('writer')
  const options=(pairs,v)=>pairs.map(([k,s])=>`<option value="${esc(k)}" ${String(k)===String(v)?'selected':''}>${esc(s)}</option>`).join('')
  const month=n=>String(Math.floor(n/12))+'-'+String(n%12+1).padStart(2,'0')
  const index=m=>Number(m.slice(0,4))*12+Number(m.slice(5))-1
  const valid=m=>/^[1-9]\d{3}-(0[1-9]|1[012])$/.test(m)
  let state
  function period(ym,code){
    const step={closing:12,month:1,vat:3,withholding:1}[code]
    const start=Math.floor(index(ym)/step)*step
    return {from:month(start),to:month(start+step-1)}
  }
  function open(plan='',periodMonth='',monthly=false){
    if(ExcelInbox.busy)return
    const p=plan&&SheetPlan.split(plan)
    const code=monthly?'month':p?.code==='withholding'?'withholding':p?.code==='sales'?'vat':'closing'
    const ym=p?.ym||(valid(periodMonth)?periodMonth:selected.slice(0,7))
    const docs=ExcelLinks.sources().map(r=>{
      const stamps=ExcelLinks.rows.get(r.id)?.flowMonths
      if(!stamps?.length)return r
      const sorted=[...stamps].sort()
      return {...r,ym:sorted.includes(ym)?ym:sorted.at(-1),stamps:sorted}
    })
    state={code,g:p?.g||([2,1,3].includes(group)?group:2),ym,...period(ym,code),docs,extras:[],picked:new Set(),message:''}
    $('modal').close()
    root().oncancel=e=>{e.preventDefault();close()}
    root().showModal()
    document.body.classList.add('fs-writing')
    paint()
    root().scrollTop=0
  }
  function close(){
    if(state.busy)return
    root().close()
    root().replaceChildren()
    document.body.classList.remove('fs-writing')
    state=null
  }
  const inPeriod=r=>(r.stamps||[r.ym]).some(m=>m>=state.from&&m<=state.to)
  function checklist(picked){
    const {from,to,code,g}=state
    const periods=Array.from({length:index(to)-index(from)+1},(_,i)=>month(index(from)+i))
    return ClosingChecks.plans(g,from,to,code).map(row=>{
      const matches=picked.filter(r=>row.kinds.includes(r.k))
      const missing=row.monthly?periods.filter(ym=>!matches.some(r=>(r.stamps||[r.ym]).includes(ym))):[]
      return {...row,status:!matches.length?'미선택':missing.length?'누락 후보 '+missing.join(' · '):'선택 '+matches.length+'개',
        check:row.required&&(!matches.length||missing.length>0)}
    })
  }
  function paint(){
    const {g,code,from,to,picked,docs,extras,result,message}=state
    const rows=[...extras,...docs].filter(r=>r.g===g)
      .sort((a,b)=>Number(!!b.file)-Number(!!a.file)||Number(inPeriod(b))-Number(inPeriod(a))||b.ym.localeCompare(a.ym))
    const chosen=rows.filter(r=>picked.has(r.id)),list=checklist(chosen)
    const planKinds=new Set(list.flatMap(s=>s.kinds))
    const opts=Object.entries(kinds).sort(([a],[b])=>Number(planKinds.has(b))-Number(planKinds.has(a)))
    const missing=list.filter(r=>r.check).length
    const issues=result?.filter(x=>x.issues.length).length
    const position=root().scrollTop
    root().innerHTML=`<div class="fs-top"><div class="grow"><small>엑셀 자료　/　기간별 점검</small><h2>회계법인 제출자료</h2></div><button id="zip-close" class="xl-outline">닫기 ✕</button></div>
      <div class="fs-inner fs-setup">
        <p class="fs-tip">기존 업무 자료를 기준으로 만든 준비 목록입니다. 회계법인에서 요청한 항목과 기간을 확인하세요. 선택한 원본 전체가 ZIP에 포함되며 외부로 발송되지 않습니다.</p>
        <div class="fs-pair">
          <label>사업장<select id="zip-site">${options([2,1,3].map(n=>[n,groups[n]]),g)}</select></label>
          <label>제출 구분<select id="zip-mode">${options(Object.entries(modes),code)}</select></label>
          <label>시작 월<input id="zip-from" type="month" value="${from}"></label>
          <label>종료 월<input id="zip-to" type="month" value="${to}"></label>
        </div>
        <section class="fs-part"><div class="bar"><h3 class="grow">자료 선택 · ${chosen.length}개</h3>
        <button class="xl-outline" id="zip-add">＋ 파일 추가</button><input id="zip-input" type="file" hidden multiple accept=".xlsx,.xlsm,.xls,.pdf"></div>
        <p>이 기기의 등록 자료와 추가 파일만 표시합니다. 분류와 귀속월을 여기에서 조정해도 원본 등록 내역은 유지됩니다.</p>
        <div class="fs-ref-list fs-docs">${rows.map((r,i)=>`<div class="fs-ref"><label><input type="checkbox" data-zip="${i}" ${picked.has(r.id)?'checked':''}>
          <span>${esc(r.name)}<small>${esc(r.ym)} · ${esc(kinds[r.k])}${inPeriod(r)?'':' · 기간 외'}${planKinds.has(r.k)?'':' · 기타 첨부'}${r.s==='review'?' · 검토 필요':''}</small></span></label>
          ${picked.has(r.id)?`<select aria-label="제출 자료 분류" data-ck="${i}">${options(opts,r.k)}</select><input aria-label="제출 귀속월" type="month" value="${r.ym}" data-ym="${i}">`:''}</div>`).join('')||'<p>이 기기에서 파일을 추가하세요. 엑셀과 PDF를 선택할 수 있습니다.</p>'}</div></section>
        <section class="fs-part"><h3>준비 목록 · 기본 자료 미확인 ${missing}종</h3>
        ${list.map(r=>`<div class="fs-line"><strong>${r.required?'기본':'선택'}　${r.label}</strong><span class="${r.check?'xl-warn':''}">${r.status}</span><small>${r.hint}</small></div>`).join('')}</section>
        ${result?`<section id="zip-result" class="fs-part"><h3>점검 결과 · 확인 필요 ${issues}개</h3>
          ${result.map(x=>`<details class="${x.issues.length?'fs-issues':'fs-notes'}" ${x.issues.length?'open':''}><summary>${esc(x.name)} · ${x.issues.length?'확인 '+x.issues.length+'건':'점검 내역'}</summary>
          <p>${x.stats.map(([a,b,c])=>esc([a,b,c].join(' '))).join(' · ')}</p><ul>${[...x.issues,...x.notes].map(line=>`<li>${esc(line)}</li>`).join('')}</ul></details>`).join('')}
          <p>원본에 포함된 다른 달의 내역, 숨김 시트, 계좌와 개인정보도 그대로 포함됩니다. 점검표와 원본을 확인하고 필요한 자료만 공유하세요.</p></section>`:''}
      </div>
      <div class="fs-bottom"><small id="zip-msg" role="status" class="grow">${esc(message||`선택 ${chosen.length}개 · 기본 미확인 ${missing}종`)}</small>
        <button class="xl-outline" id="zip-inspect" ${chosen.length?'':'disabled'}>선택 자료 점검</button><button id="zip-save" class="primary" ${result?'':'disabled'}>ZIP 저장 ↓</button></div>`
    root().scrollTop=position
    $('zip-close').onclick=close
    function update(change={}){
      const scroll=root().querySelector('.fs-docs').scrollTop
      Object.assign(state,change,{result:null,message:''})
      paint()
      root().querySelector('.fs-docs').scrollTop=scroll
    }
    $('zip-site').onchange=e=>update({g:+e.target.value,picked:new Set()})
    $('zip-mode').onchange=e=>update({code:e.target.value,...period(state.ym,e.target.value),picked:new Set()})
    for(const key of ['from','to'])$('zip-'+key).onchange=e=>{
      const v=e.target.value
      if(!valid(v)){paint();return}
      const change={[key]:v,ym:v}
      if(key==='from'&&v>to)change.to=v
      if(key==='to'&&v<from)change.from=v
      if(index(change.to||to)-index(change.from||from)>=36){alert('한 번에 최대 36개월씩 선택하세요.');paint();return}
      update(change)
    }
    root().querySelectorAll('[data-zip]').forEach(el=>el.onchange=()=>{
      const r=rows[+el.dataset.zip]
      if(el.checked)picked.add(r.id);else picked.delete(r.id)
      update()
    })
    root().querySelectorAll('[data-ck]').forEach(el=>el.onchange=()=>{rows[+el.dataset.ck].k=el.value;update()})
    root().querySelectorAll('[data-ym]').forEach(el=>el.onchange=()=>{if(valid(el.value))Object.assign(rows[+el.dataset.ym],{ym:el.value,stamps:undefined});update()})
    $('zip-add').onclick=()=>$('zip-input').click()
    $('zip-input').onchange=e=>add([...e.target.files])
    $('zip-inspect').onclick=()=>inspect(chosen)
    $('zip-save').onclick=()=>save(list,missing,issues)
  }
  function busy(message){
    state.busy=true
    root().querySelectorAll('button,select,input').forEach(el=>el.disabled=true)
    $('zip-msg').textContent=message
  }
  async function add(files){
    if(!files.length)return
    state.result=null
    const {g,ym}=state
    let skipped=0,added=0
    for(const file of files){
      busy(`자료 분류 중　${added+skipped+1} / ${files.length}`)
      try{
        if(!/\.(pdf|xls[xm]?)$/i.test(file.name)||file.name.startsWith('~$')||file.size>32*1024*1024||!file.size)throw Error()
        const pdf=/\.pdf$/i.test(file.name)
        const info=pdf?{}:await SheetStore.run({action:'scan',file,path:file.name,ym})
        const id=crypto.randomUUID()
        state.extras.unshift({file,id,g,name:file.name,k:info.kind||'other',ym:info.ym||ym,siteHint:info.g,s:'review'})
        state.picked.add(id)
        added++
      }catch{skipped++}
    }
    state.message=`${added}개 추가${skipped?' · 형식·암호·32MB 초과 등으로 '+skipped+'개 제외':''} · 사업장과 기간을 확인하세요.`
    state.busy=false;paint()
  }
  async function inspect(rows){
    const {g,from,to,code}=state
    state.result=null
    const seen=new Set(),result=[]
    let total=0
    try{
      for(const r of rows){
        busy(`파일 확인 중　${result.length+1} / ${rows.length}`)
        const file=r.file||(await ExcelLinks.read(r.id))?.file
        if(!file)throw Error('이 기기에 원본이 없습니다. 파일을 다시 선택하세요.')
        total+=file.size
        if(total>200*1024*1024)throw Error('200MB 이내로 나눠서 선택하세요.')
        const hash=Array.from(new Uint8Array(await crypto.subtle.digest('SHA-256',await file.arrayBuffer()))).join('-')
        if(seen.has(hash))throw Error('중복 파일이 있습니다. 하나만 선택하세요. '+file.name)
        seen.add(hash)
        let check
        if(/\.pdf$/i.test(file.name))check={stats:[],notes:[],issues:['PDF 첨부 내용은 직접 확인하세요.']}
        else{
          try{check=await SheetStore.run({action:'closing',file,kind:r.k,scope:{g,from,to,code}})}
          catch{check={stats:[],notes:[],issues:['내용을 점검하지 못했습니다. 열림 여부와 자료 범위를 직접 확인하세요.']}}
        }
        if(!inPeriod(r))check.issues.unshift('등록월이 기간에 포함되지 않습니다. 연간 자료 또는 신고월인지 확인하세요.')
        if(r.siteHint&&r.siteHint!==g)check.issues.unshift('파일상 사업장이 '+groups[r.siteHint]+'으로 추정됩니다. 다른 사업장 자료인지 확인하세요.')
        if(r.s==='review')check.notes.unshift('선택한 사업장과 자료 분류를 확인하세요.')
        result.push({...r,file,...check})
      }
      state.result=result
      state.message='점검 완료 · 발송 전 원본을 확인하세요.'
    }catch(e){state.message=e.message}
    finally{state.busy=false;paint();$('zip-result')?.scrollIntoView({block:'start'})}
  }
  const csv=rows=>'\ufeff'+rows.map(cells=>cells.map(x=>{
    const v=String(x??'').replace(/[\r\n\t]/g,' ')
    return '"'+(/^\s*[=+\-@]/.test(v)?"'":'')+v.replaceAll('"','""')+'"'
  }).join(',')).join('\r\n')
  async function save(list,missing,issues){
    const {g,code,from,to,result}=state
    if(!result||!confirm(`선택한 원본 ${result.length}개 전체를 포함합니다.\n기본 자료 미확인 ${missing}종 · 확인 필요 파일 ${issues}개\n개인정보와 다른 시트도 포함된 ZIP을 이 기기에 저장할까요?`))return
    try{
      const empty=new Uint8Array(22)
      empty.set([80,75,5,6])
      const pack=OfficePackage.open(empty)
      const inventory=[['사업장','구분','시작 월','종료 월','귀속월','자료 종류','포함 파일','점검 결과','확인 사항','참고']]
      for(const [i,r] of result.entries()){
        busy(`ZIP 생성 중　${i+1} / ${result.length}`)
        const path=`${kinds[r.k]}/${String(i+1).padStart(3,'0')}_${r.name.replace(/[\\/:*?"<>|\x00-\x1f]/g,'_')}`
        await pack.writeBytes(path,new Uint8Array(await r.file.arrayBuffer()))
        inventory.push([groups[g],modes[code],from,to,r.ym,kinds[r.k],path,r.issues.length?'확인 필요':'점검함',r.issues.join(' / '),r.notes.join(' / ')])
      }
      await pack.write('00_포함파일.csv',csv(inventory))
      await pack.write('01_준비목록.csv',csv([['구분','자료','선택 상태','확인 기준'],...list.map(r=>[r.required?'기본':'선택',r.label,r.status,r.hint])]))
      const a=document.createElement('a')
      a.href=URL.createObjectURL(pack.blob('application/zip'))
      a.download=[groups[g],modes[code],from,to,missing||issues?'검토필요':'점검본'].join('_')+'.zip'
      a.click();setTimeout(()=>URL.revokeObjectURL(a.href),60000)
      state.message='ZIP 생성 완료 · 외부 발송 내역 없음'
    }catch{state.message='묶음을 만들 수 없습니다. 파일 수를 줄여 다시 시도하세요.'}
    finally{state.busy=false;paint()}
  }
  return {open}
})()
