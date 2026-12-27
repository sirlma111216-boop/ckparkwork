// Read-only reconciliation lives in the same local storage boundary as the Excel files.
const PeriodDesk=(()=>{
  const root=()=>$('writer'),sites=[2,1,3],money=v=>Number.isFinite(v)?v.toLocaleString('ko-KR'):'—'
  const valid=ym=>/^(?:19|20|21)\d\d-(?:0[1-9]|1[012])$/.test(ym)
  const details=messages=>messages.map(s=>`<li>${esc(s)}</li>`).join('')
  let state
  function open(ym=selected.slice(0,7)){
    if(root().open||!valid(ym))return
    state={ym,year:false}
    root().innerHTML=`<div class="period-panel"><header><div><small>연결 엑셀 · 이 PC에서만 처리</small><h2>월마감 · 연마감</h2></div>
      <button id="period-close">닫기 ✕</button></header>
      <div class="period-tools"><input type="month" id="period-ym" aria-label="기준 월" value="${ym}" min="1900-01" max="2199-12">
      <button id="period-month" aria-pressed="true">월마감</button><button id="period-year" aria-pressed="false">연마감</button>
      <button id="period-refresh">다시 대조</button><button id="period-package">회계법인 제출자료 ›</button></div>
      <p id="period-status" role="status"></p><div id="period-result"></div></div>`
    root().oncancel=e=>{e.preventDefault();close()}
    $('period-close').onclick=close
    $('period-ym').onchange=()=>{if(valid($('period-ym').value)){state.ym=$('period-ym').value;scan()}else $('period-ym').value=state.ym}
    $('period-month').onclick=()=>{state.year=false;scan()}
    $('period-year').onclick=()=>{state.year=true;scan()}
    $('period-refresh').onclick=()=>scan()
    $('period-package').onclick=()=>{const {year,end}=state;close();ClosingDesk.open('',end,!year)}
    root().showModal()
    document.body.classList.add('fs-writing')
    scan()
  }
  function close(){
    if(state?.writing)return
    state?.client?.close()
    state=null
    root().close();root().replaceChildren()
    document.body.classList.remove('fs-writing')
    ExcelLinks.refresh()
  }
  function busy(flag){
    for(const el of root().querySelectorAll('button,input'))if(el.id!=='period-close')el.disabled=flag
    $('period-close').disabled=!!state.writing
  }
  function status(msg){$('period-status').textContent=msg}
  async function read(s,r,months){
    const src=await ExcelLinks.read(r.id)
    let prior
    if(src.g===2&&src.k==='ledger'&&src.rootName&&src.flowMonths?.length===1){
      const prev=month(src.flowMonths[0],-1).slice(0,7)
      const same=[...ExcelLinks.rows.values()].filter(b=>b.rootName===src.rootName&&b.checked&&!b.missing&&!b.error&&b.handle&&b.g===2&&b.k==='ledger'&&b.flowMonths?.includes(prev))
      if(same.length===1)prior=await same[0].handle.getFile().catch(()=>null)
    }
    const records=(await s.client.run({action:'period',file:src.file,kind:src.k,g:src.g,prior}))
      .filter(t=>months.includes(t.date.slice(0,7)))
    const medical=[]
    if(src.g===2&&src.k==='ledger')await Promise.all(records.map(async t=>{
      const sync=await SheetStore.get('flow:status:'+src.id+':'+t.date)
      if(sync?.care==='medical')medical.push(t.date)
      if(sync?.pending||sync?.issues?.length||Object.values(sync?.results||{}).some(item=>item.issues?.length))t.issues.push('연관 문서 자동 반영 상태 확인')
    }))
    return {id:src.id,k:src.k,g:src.g,hash:src.hash,records,medical}
  }
  async function scan(message=''){
    const s=state,{ym,year}=s
    const first=year?ym.slice(0,4)+'-01':ym
    const months=Array.from({length:year?12:1},(_,i)=>month(first,i).slice(0,7))
    const prev=month(first,-1).slice(0,7),scope=[prev,...months]
    const evidence=r=>r.g===2&&['cash','receipt','bank'].includes(r.k)&&/현금수입|통장입금내역|병원비입금/.test(r.name.replace(/\s/g,''))
    const rows=[...ExcelLinks.rows.values()].filter(r=>r.handle&&!r.missing&&
      (evidence(r)||(r.k==='ledger'||r.g===2&&['report','monthly'].includes(r.k))&&scope.some(m=>NextBooks.belongs(r,m))))
    Object.assign(s,{months,end:months.at(-1),books:[],failed:[],client:ExcelLinks.workerPool()})
    s.key='flow:period:'+(year?ym.slice(0,4):ym)
    $('period-result').replaceChildren()
    $('period-year').setAttribute('aria-pressed',year)
    $('period-month').setAttribute('aria-pressed',!year)
    busy(true)
    try{
      for(const [i,r] of rows.entries()){
        if(s!==state)return
        status(`장부 확인 중 · ${i+1} / ${rows.length}`)
        try{
          const b=await read(s,r,scope)
          if(!b.records.length){if(!evidence(r))s.failed.push(r.name)}
          else s.books.push(b)
        }catch{s.failed.push(r.name)}
      }
      if(s!==state)return
      s.prev=await SheetStore.get(s.key)
      if(s!==state)return
      s.lines=FlowSummary.build(scope,s.books,off,today).filter(r=>r.ym!==prev)
      const start=first+'-01',end=before(add(month(s.end,1),-1))
      s.pending=[...new Map(months.flatMap(m=>schedule(m+'-01')).filter(t=>!t.done&&t.next>=start&&t.next<=end&&t.next<=today&&
        (!(t.n||t.type==='매일')||!db.start||t.d>=db.start||t.p)).map(t=>[t.key,t])).values()]
      for(const m of months){
        const d=before(add(month(m,1),-1)),key=m+'-01'
        if(d>today||d<db.start)continue
        const list=db.annual[key]??annual[+m.slice(-2)-1].split(/ · | \/ /).filter(Boolean)
        list.forEach((title,i)=>{if(!db.progress[key+i])s.pending.push({title,key:key+i,g:0,steps:['연간 업무 확인'],p:0,next:d})})
      }
      s.open=today<end
      s.checks=s.lines.filter(r=>r.issues.length).length
      s.plan=NextBooks.plan(s.end)
      s.signature=JSON.stringify([s.books.map(b=>b.id+b.hash).sort(),s.lines,s.pending.map(t=>t.key).sort(),s.failed.length,s.open])
      paint(s,message)
    }catch(e){if(s===state)status('장부 확인 중단 · '+e.message)}
    finally{s.client.close();if(s===state)busy(false)}
  }
  function paint(s,message){
    const {year,lines,books,checks,failed,open,pending,prev,plan,end}=s
    const next=month(end,1).slice(0,7),day=nextBusinessDay(next+'-01')
    const notice=[open?'기간 진행 중':'',checks?`확인 필요 ${checks}곳`:'',failed.length?`읽기 보류 ${failed.length}개`:'',pending.length?`완료 기록 확인 ${pending.length}건`:''].filter(Boolean)
    s.label=notice.length?'중간 대조':'대조 완료'
    status(`${year?end.slice(0,4)+'년':end} · ${s.label} · 직전 월 포함 ${books.length}개 파일 대조${notice.length?' · '+notice.join(' · '):''}`)
    const cards=sites.map(g=>{
      const rows=lines.filter(r=>r.g===g)
      const usable=rows.filter(r=>[r.income,r.expense].every(Number.isFinite))
      const sum=k=>usable.length?usable.reduce((a,b)=>a+b[k],0):null
      return `<article><strong>${esc(groups[g])}</strong><small>${year?usable.length+'개월 집계':rows[0].count+(g===2?'일 기록':'일 거래')} · 원</small>
        <div>수입 <b>${money(sum('income'))}</b></div><div>지출 <b>${money(sum('expense'))}</b></div><div>마감 잔액 <b>${money(rows.at(-1).closing)}</b></div></article>`
    }).join('')
    const rows=lines.map(r=>{
      const files=books.filter(b=>['ledger','monthly','report'].includes(b.k)&&b.g===r.g&&b.records.some(item=>item.date.startsWith(r.ym)))
      const fix=files.map(b=>{
        const file=ExcelLinks.rows.get(b.id)
        return `<button data-source="${esc(b.id)}" data-month="${r.ym}">${esc(file?.name||'연결 장부')} ›</button>`
      }).join('')
      const label=r.issues.length?'확인 '+r.issues.length:r.ym>today.slice(0,7)?'예정':r.advice.length?'안내':'일치'
      return `<details class="period-line" ${!year&&r.issues.length?'open':''}>
        <summary><b>${+r.ym.slice(5)}월 · ${esc(groups[r.g])}</b><span>${money(r.income)}</span><span>${money(r.expense)}</span><span>${money(r.closing)}</span><em class="${r.issues.length?'warn':''}">${label}</em></summary>
        <div>기초 잔액 ${money(r.opening)} · 마감 잔액 ${money(r.closing)}
        ${FlowReview.detail(s,r)}
        ${r.issues.length?`<ul class="warn">${details(r.issues)}</ul>`:''}${r.advice.length?`<details class="review-notes"><summary>자동 대조 근거 ${r.advice.length}개</summary><ul>${details(r.advice)}</ul></details>`:''}
        <div class="period-links">${fix}</div></div></details>`
    }).join('')
    const available=open?[]:plan.filter(x=>!x.reason)
    $('period-result').innerHTML=`${message?`<p class="period-feedback">${esc(message)}</p>`:''}
      <div class="period-cards">${cards}</div>
      <p>경리장부 기준 · 계좌 간 대체 제외 · 누락이 있으면 확인된 금액만 합산합니다. ‘—’는 확인할 수 없는 금액입니다.</p>
      ${failed.length?`<details><summary>기간·양식 또는 권한 확인 ${failed.length}개</summary><ul>${details(failed)}</ul></details>`:''}
      ${pending.length?`<details><summary>완료 기록이 없는 업무 ${pending.length}건</summary><ul>${details(pending.map(t=>`${t.next} · ${groups[t.g]} · ${t.title} · ${t.steps[t.p]}`))}</ul></details>`:''}
      <div class="period-head"><b>장부별 대조</b><span>수입</span><span>지출</span><span>마감 잔액</span><span>상태</span></div>${rows}
      <div class="period-save"><button id="period-save">${s.label} 기록 저장</button><span id="period-log">${prev?`직전 기록 · ${esc(prev.at)} · ${prev.signature===s.signature?'변경 없음':'변경됨'}`:'이 브라우저에 대조 결과를 기록합니다.'}</span></div>
      <section><h3>${next} 장부 준비</h3><p>${open?`마지막 영업일 ${before(add(month(end,1),-1))}부터 이월할 수 있습니다. `:''}첫 영업일 ${day} · 직전 잔액만 이월합니다. 작성 내역은 비우고 기존 파일은 유지합니다. 새 파일에는 도형·주석·외부 연결이 포함되지 않습니다.</p>
      ${plan.map(x=>`<div class="period-next"><strong>${esc(x.name)}</strong><small>${esc(x.reason||'기준 · '+x.src.path)}</small></div>`).join('')}
      ${available.length?`<button class="primary" id="period-create">새 장부 ${available.length}개 만들기</button>`:''}</section>`
    for(const el of root().querySelectorAll('[data-restore]'))el.onclick=async()=>{
      s.writing=true;busy(true)
      status('경리일보와 월간 빈칸을 확인하고 있습니다.')
      let msg
      try{msg=await FlowReview.recover(s,el.dataset.restore)}catch(e){msg='복원 확인 필요 · '+e.message}
      finally{s.writing=false}
      root().scrollTop=0
      await scan(msg)
    }
    for(const el of root().querySelectorAll('[data-source]'))el.onclick=()=>{
      const {source,month:m}=el.dataset
      const rec=books.find(b=>b.id===source).records.filter(r=>r.date.startsWith(m)).at(-1)
      close();ExcelLinks.launch(source,true,false,rec.date.length===10?rec.date:m+'-01')
    }
    $('period-save').onclick=async()=>{
      const at=new Date().toLocaleString('ko-KR',{timeZone:'Asia/Seoul'})
      try{
        await SheetStore.commit([[s.key,{flow:true,at,signature:s.signature,lines,label:s.label}]])
        if(s===state)$('period-log').textContent=s.label+' 저장됨 · '+at
      }catch{if(s===state)$('period-log').textContent='저장 공간을 확인하고 다시 시도하세요.'}
    }
    if(available.length)$('period-create').onclick=()=>roll(s,available,day)
  }
  async function roll(s,list,day){
    if(!confirm(`${s.label} · ${day} 기준 새 장부 ${list.length}개를 연결 폴더에 만들까요?\n기존 파일은 보존됩니다. 이월 후 전월 잔액을 바꾸면 새 장부와 다시 대조하세요.`))return
    s.writing=true;busy(true)
    let count=0
    const errors=[]
    try{
      for(const x of list){
        status(`새 장부 검증 중 · ${x.name}`)
        try{
          const checked=s.books.find(b=>b.id===x.src.id)
          if(!checked||checked.hash!==x.src.hash)throw Error('장부를 다시 대조하세요.')
          await ExcelLinks.newPeriod(x.src,day)
          count++
        }catch(e){errors.push(x.name+' · '+e.message)}
      }
    }finally{s.writing=false}
    root().scrollTop=0
    await scan(`새 장부 ${count}개 생성 · 기존 파일 유지${errors.length?'\n'+errors.join('\n'):''}`)
  }
  return {open}
})()
