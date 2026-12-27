// The scan is read-only. Fee corrections require a separate confirmed action.
window.DayClose=(()=>{
  const kinds={ledger:'경리일보',report:'총무과 일일보고서',monthly:'월간 수입지출내역'}
  const money=v=>Number.isFinite(v)?v.toLocaleString('ko-KR')+'원':'미확인'
  const local=key=>SheetStore.get(key).catch(()=>null)
  let state,originalLabel

  function tasks(day,all){
    const pending=queue(day,all)
    const routine=all.filter(t=>t.type==='매일'&&t.d===day)
    const later=all.filter(t=>t.a&&!t.done&&t.days[0]<=day&&t.next>day)
    const finished=all.filter(t=>t.done&&!routine.includes(t)&&(t.d===day||db.completedOn?.[t.key]?.[t.p-1]===day))
    const due=[],older=[]
    // A late approval and today's next step can belong to the same task.
    // Split the actual pending stages by date and count the task just once.
    const slots=t=>t.days.map((d,i)=>({i,d})).filter(x=>x.i>=t.p&&x.d<=day)
    for(const t of pending){
      if(routine.includes(t))continue
      const stages=slots(t),past=stages.filter(x=>x.d<day),now=stages.filter(x=>x.d===day)
      if(past.length)older.push({t,stages:past})
      if(now.length)due.push({t,stages:now})
    }
    const remaining=pending.reduce((n,t)=>n+slots(t).length,0)
    const wrap=t=>({t,stages:slots(t)})
    return {routine:routine.map(wrap),due,older,later:later.map(wrap),finished:finished.map(wrap),remaining,count:pending.length}
  }

  function section(title,list,day,expand=false){
    const steps=list.reduce((n,e)=>n+e.stages.length,0)
    const count=steps?list.length+'건 · 남은 단계 '+steps+'개':list.length+'건'
    if(!list.length)return '<div class="dc-none">'+title+' · 없음</div>'
    return `<details ${expand&&steps?'open':''}><summary>${title} <b>${count}</b></summary>${[...list].sort((a,b)=>Number(a.t.done)-Number(b.t.done)).map(({t,stages})=>{
      const step=({d,i})=>md(d)+' '+(t.a?t.steps[i]:'처리 예정')
      const next=t.done?'완료':!stages.length?'다음 · '+step({i:t.p,d:t.next}):stages.map(step).join(' → ')
      const order=stages[0]?.i>t.p?' · 앞 단계부터 진행':''
      const stage=t.a?' · '+t.p+'/'+t.steps.length+'단계 · 처리일 '+md(t.d):''
      return `<button type="button" class="dc-task ${t.done?'dc-done':''}" data-task="${pool.indexOf(t)}">
        <span>${esc(groups[t.g])} · <strong>${esc(t.title)}</strong><small>${esc(next+order+stage)}</small></span><span>›</span></button>`
    }).join('')}</details>`
  }

  function pick(k,day,source,prefs,g=2){
    const ym=day.slice(0,7)
    const list=[...ExcelLinks.rows.values()].filter(r=>r.g===g&&r.k===k&&!r.missing&&
      (!source||r.rootName===source.rootName)&&NextBooks.belongs(r,ym))
    const chosen=k==='ledger'&&list.length>1&&typeof StartGuide!=='undefined'?
      StartGuide.chosen(list,g)?.id:prefs?.[k]
    if(chosen==='off')return {issue:'연결이 꺼져 있습니다.'}
    const row=chosen?list.find(r=>r.id===chosen):list.length===1?list[0]:null
    if(!row)return {issue:chosen?'지정한 연결 파일을 찾을 수 없습니다.':list.length?'같은 달 장부가 여러 개입니다. 길잡이에서 해당 사업장의 장부를 선택하세요.':g!==2?'해당 연도 경리일보의 월 시트를 찾지 못했습니다. 폴더와 귀속월을 확인하세요.':'이달의 연결 파일이 없습니다.'}
    if(!row.handle||row.error)return {issue:'연결 파일의 권한과 열기 제한을 확인하세요.'}
    if(!row.checked)return {issue:'폴더 분류가 끝나면 다시 점검하세요.'}
    return {row}
  }

  async function inspect(day,k,source,prefs,g=2){
    const {row,issue}=pick(k,day,source,prefs,g)
    const result={k,g,issues:issue?[issue]:[],notes:[]}
    if(!row)return result
    try{
      const src=await ExcelLinks.read(row.id)
      if(!src?.file||src.g!==g||src.k!==k||!NextBooks.belongs(src,day.slice(0,7)))throw Error()
      result.src=src
      const records=await SheetStore.run({action:'period',file:src.file,kind:k,g,checkDay:day})
      const period=k==='monthly'||g!==2?day.slice(0,7):day
      const matches=records.filter(t=>t.date===period)
      if(matches.length!==1){result.issues.push(matches.length?'같은 기간의 시트가 중복됩니다.':'선택한 날짜의 자료를 찾지 못했습니다.');return result}
      const rec=matches[0]
      result.stamp=rec.dayStamp
      result.issues.push(...(rec.issues||[]))
      result.notes.push(...(rec.advice||[]))
      if(g!==2){
        result.title='경리일보 · '+Number(day.slice(5,7))+'월 시트'
        result.value=rec.day
        const v=rec.day,m=rec.monthCheck
        if(!v||!m)result.issues.push('선택한 날짜의 거래 구역과 합계 범위를 확인하세요.')
        else{
          result.issues.push(...new Set([...(v.issues||[]),...(m.issues||[])]))
          if(!m.matched&&!result.issues.length)result.issues.push('월 시트와 명세의 합계를 확인하세요.')
          if(v.empty)result.notes.push('선택일 거래 없음 · 월 시트의 날짜와 잔액을 확인했습니다.')
          if(m.matched){
            result.notes.push('월 누계 수입 '+money(m.income)+' · 지출 '+money(m.expense))
            result.notes.push('계좌 '+v.accounts.length+'개 · 거래 명세, 소계, 자금현황과 이월 잔액 일치')
          }
          if(v.moveIn||v.moveOut)result.notes.push('내부 대체 · 입금 '+money(v.moveIn)+' / 출금 '+money(v.moveOut))
          if(![v.income,v.expense,v.opening,v.closing].every(Number.isFinite))result.issues.push('날짜와 계좌별 잔액 확인이 필요합니다.')
        }
        for(const x of rec.related||[]){
          const label=x.kind==='profit'?'상가손익':'지출예상금액'
          if(x.matched)result.notes.push(label+' · 산술 검산 '+x.checked+'개 일치 (실거래 합계에서 제외)')
          else result.issues.push(label+'의 계산식을 확인하세요.')
        }
        if(src.lastDay===day&&src.lastEdit&&!src.changed)result.notes.push('PC 저장 기록 확인')
        else if(src.changed)result.notes.push('외부 변경 후 현재 파일을 다시 읽었습니다.')
        result.issues=[...new Set(result.issues)]
        return result
      }
      const daily=k==='monthly'?rec.days?.filter(t=>t.date===day):[rec]
      if(daily?.length!==1){result.issues.push('해당 날짜의 수입·지출 내역을 확인하세요.');return result}
      result.value=daily[0]
      if(!['income','expense'].every(f=>Number.isFinite(result.value[f])))result.issues.push('수입·지출 금액 미확인')
      if(k==='ledger'&&![rec.opening,rec.closing].every(Number.isFinite))result.issues.push('기초·마감 잔액 미확인')
    }catch{result.issues.push('파일을 읽을 수 없습니다. Excel에서 닫고 폴더 권한을 확인하세요.')}
    return result
  }

  async function reconcile(day,prior){
    const same=b=>!!b.stamp&&prior?.proof?.[b.k]?.id===b.src?.id&&prior.proof[b.k].stamp===b.stamp
    const ledger=await inspect(day,'ledger'),src=ledger.src
    const status=src&&await local('flow:status:'+src.id+':'+day)
    const prefs=src&&(await local('flow:targets:'+src.id+':'+day.slice(0,7)))?.prefs
    const unchanged=!!src?.hash&&status?.hash===src.hash
    const fresh=unchanged||!!status&&same(ledger)
    if(src){
      if(fresh&&same(ledger))ledger.notes.push('점검 기록과 해당 날짜의 시트 일치')
      else if(src.lastDay===day&&src.lastEdit&&!src.changed&&fresh)ledger.notes.push('PC 저장 기록 확인')
      else ledger.issues.push('당일 PC 저장 기록 미확인')
      if(status&&!fresh)ledger.issues.push('저장 기록 이후 원본이 변경되었습니다.')
      if(fresh&&status.pending)ledger.issues.push('연관 문서 반영 중 또는 중단')
      if(fresh&&status.issues?.length)ledger.issues.push('경리일보의 연관 문서에서 보류 사유를 확인하세요.')
    }
    const results=[ledger]
    for(const k of ['report','monthly']){
      const target=await inspect(day,k,src,prefs)
      results.push(target)
      if(!target.src)continue
      const hit=status?.results?.[k]
      if(!fresh||status.pending||!hit||hit.id!==target.src.id)target.issues.push('당일 자동 반영 기록 미확인')
      else if(hit.issues?.length)target.issues.push('자동 반영 보류 항목이 있습니다.')
      else if(hit.count>0){
        const history=await local('flow:history:'+hit.id+':'+day)
        if(history?.pending||history?.sourceId!==src.id||history.hash!==target.src.hash&&!same(target))target.issues.push('마지막 반영 기록과 현재 파일을 다시 확인하세요.')
        else target.notes.push(hit.count+'칸 자동 반영 기록 확인')
      }else if(hit.message==='일치 확인')target.notes.push('저장 시 기존 내역과 일치')
      else target.issues.push('자동 반영 결과 미확인')
      const a=ledger.value,b=target.value
      if(!a||!b){target.issues.push('당일 금액 대조 미확인');continue}
      const diffs=[]
      for(const f of ['income','expense']){
        if(!Number.isFinite(a[f])||!Number.isFinite(b[f])){diffs.push('금액 미확인');continue}
        if(a[f]===b[f])continue
        if(f==='income'&&k==='report'&&fresh&&status.care==='medical'&&Number.isFinite(a.bankCare)&&a[f]-a.bankCare===b[f])
          target.notes.push('설정에 따라 계좌 간병비 제외')
        else diffs.push((f==='income'?'수입':'지출')+' 차이 '+money(Math.abs(a[f]-b[f])))
      }
      if(diffs.length)target.issues.push(...new Set(diffs))
      else target.notes.push('당일 수입·지출 합계 일치')
    }
    for(const g of [1,3]){
      const branch=await inspect(day,'ledger',null,null,g)
      const proof=prior?.proof?.[g+'-ledger']
      if(branch.stamp&&proof?.id===branch.src?.id&&proof?.stamp){
        if(proof.stamp===branch.stamp)branch.notes.push('점검 당시의 선택일 거래와 일치')
        else branch.notes.push('점검 이후 선택일 거래가 변경되었습니다. 금액을 확인하고 기록을 갱신하세요.')
      }
      results.push(branch)
    }
    return results
  }

  function repairHTML(b,index,day){
    if(day>today||!b.src||!b.peer||!b.repairs?.length)return ''
    return `<div class="dc-repair">
      <strong>교정할 항목 ${b.repairs.length}건</strong>
      <ul>${b.repairs.map(msg=>'<li>'+esc(msg)+'</li>').join('')}</ul>
      <p>Excel에서 두 파일을 닫아 주세요. 원본을 백업한 뒤 위 항목만 저장합니다. 청구 금액은 바뀌지 않습니다.</p>
      <button type="button" class="primary" data-repair="${index}">교정 후 저장</button>
      <p id="dc-repair-${index}" role="status"></p></div>`
  }
  async function repair(b,index,day,s){
    if(state!==s||s.repairing||day>today||$('dc-refresh').disabled||$('dc-save').disabled)return
    const names=[b.src,b.peer].map(r=>r.path||r.name)
    if(!confirm(['관리비 파일에 아래 교정 내용을 저장할까요?',...names,'',...b.repairs,'',
      'Excel에서 두 파일을 닫아 주세요. 변경 전 원본을 백업하며 청구 금액은 유지합니다.'].join('\n')))return
    const message=$('dc-repair-'+index)
    s.repairing=true
    const buttons=$('day-close').querySelectorAll('button:enabled')
    for(const button of buttons)button.disabled=true
    message.textContent='원본을 백업하고 교정 내용을 저장하고 있습니다.'
    let saved=false
    try{
      await FeeRepair.apply(b)
      saved=true
    }catch(error){
      message.className='dc-warn'
      message.textContent=(error?.message||'저장 결과를 확인할 수 없습니다.')+' Excel에서 파일을 닫고 폴더 권한을 확인한 뒤 ‘다시 점검’을 누르세요.'
    }finally{
      s.repairing=false
      for(const button of buttons)button.disabled=false
    }
    if(state!==s)return
    if(saved)return scan(day,b.src.id)
    // A partial write or external change can invalidate the old comparison.
    $('dc-state').className='dc-attention'
    $('dc-state').textContent='관리비 교정 결과를 확인할 수 없습니다. 장부를 다시 점검하세요.'
    $('dc-save').disabled=true
    for(const el of $('dc-books').querySelectorAll('[data-repair]'))el.disabled=true
  }
  function bookHTML(b,index,day,repaired){
    const v=b.value
    const title=b.title||kinds[b.k]
    const id=b.g===2&&kinds[b.k]&&!b.extra?b.k:'item-'+index
    return `<div class="dc-book"><div class="bar"><strong class="grow">${esc(title)}</strong>
      ${b.peer?`<button data-peer="${index}">명세서 열기</button>`:''}
      ${b.src?`<button data-book="${id}" aria-label="${esc(groups[b.g]+' '+title)} 열기">열기 ›</button>`:''}</div>
      ${b.peer&&b.src?`<small>총괄표 · ${esc(b.src.path||b.src.name)}</small><small>명세서 · ${esc(b.peer.path||b.peer.name)}</small>`:
        b.extra&&b.src?'<small>'+esc(b.src.path||b.src.name)+'</small>':''}
      ${repaired&&b.src?.id===repaired?'<p id="dc-repaired" role="status" tabindex="-1">교정 내용을 저장하고 다시 점검했습니다.</p>':''}
      ${(b.taxes||[]).map((r,i)=>`<button data-tax="${index},${i}">원천세 열기 · ${esc(r.path||r.name)}</button>`).join('')}
      ${v&&b.g!==2?'<small>기초 잔액 '+money(v.opening)+' · 거래 '+v.count+'건</small>':''}
      ${v?`<div>수입 ${money(v.income)} · 지출 ${money(v.expense)}</div>`:''}
      ${v&&b.k==='ledger'?'<div>마감 잔액 '+money(v.closing)+'</div>':''}
      ${v?.accounts?.length?`<details><summary>계좌별 잔액 보기</summary>${v.accounts.map(a=>`<small>원본 ${a.row}행 · ${money(a.opening)} → ${money(a.closing)}</small>`).join('')}</details>`:''}
      ${b.notes.map(msg=>'<small>'+esc(msg)+'</small>').join('')}
      ${b.unused?.length?`<details><summary>선택일 내역이 없는 자료 ${b.unused.length}개</summary>${b.unused.map(s=>'<small>'+esc(s)+'</small>').join('')}</details>`:''}
      ${b.issues.map(msg=>'<p class="dc-warn">'+esc(msg)+'</p>').join('')}${repairHTML(b,index,day)}</div>`
  }

  function close(){
    state=null
    const root=$('writer')
    if(originalLabel===null)root.removeAttribute('aria-label')
    else root.setAttribute('aria-label',originalLabel)
    root.oncancel=null
    root.close();root.replaceChildren()
    document.body.classList.remove('fs-writing')
    ExcelLinks.refresh()
  }
  function open(){
    const root=$('writer')
    if(root.open||$('modal').open)return
    const day=selected
    originalLabel=root.getAttribute('aria-label')
    root.setAttribute('aria-label',day+' 하루 마감 점검')
    root.innerHTML=`<div id="day-close">
      <div class="dc-head bar"><div class="grow"><small>${esc(day)} · 전체 사업장</small><h2>하루 마감 점검</h2></div>
        <button id="dc-refresh">다시 점검</button><button id="dc-close">닫기 ✕</button></div>
      <div id="dc-state" role="status"></div>
      <nav id="dc-sites" aria-label="사업장별 마감 결과로 이동"></nav>
      <div class="dc-foot"><div class="bar"><div class="grow">
        <p>결재 요청·승인, 송금, 보고서 전송은 직접 진행하세요.</p>
        <small>점검 결과는 이 브라우저에만 저장됩니다.</small><span id="dc-log" role="status"></span></div>
        <button id="dc-save" class="primary">점검 기록 저장</button></div></div>
      <div class="dc-grid"><section><h3>처리할 일</h3><p>현재 진행 기준입니다. 항목을 눌러 처리하세요. 지난 일일 루틴은 제외합니다.</p>
        <div id="dc-tasks"></div><button id="dc-approval">결재 관리 ›</button></section>
        <section><h3>사업장별 장부 대조</h3><p>점검할 때는 이 PC의 파일을 읽기만 합니다. 관리비 교정은 저장을 확인한 뒤에만 적용됩니다.</p><div id="dc-books"></div>
        <button id="dc-folder">폴더와 연결 파일 확인 ›</button></section></div></div>`
    root.oncancel=e=>{e.preventDefault();if(!state?.repairing)close()}
    $('dc-close').onclick=close
    $('dc-refresh').onclick=()=>scan(day)
    $('dc-approval').onclick=()=>{close();openApprovalQueue()}
    $('dc-folder').onclick=()=>{close();page(6);$('xf-panel')?.scrollIntoView({block:'center'})}
    root.showModal()
    document.body.classList.add('fs-writing')
    return scan(day)
  }
  async function scan(day,repaired){
    const s=state={},key='flow:day:'+day
    const p=tasks(day,pool)
    $('dc-state').textContent=repaired?'교정 내용을 저장했습니다. 장부를 다시 점검하고 있습니다.':'장부 확인 중…'
    $('dc-state').className=''
    $('dc-books').textContent='연결한 엑셀 파일을 읽고 있습니다.'
    $('dc-sites').innerHTML=''
    $('dc-save').disabled=$('dc-refresh').disabled=true
    $('dc-log').textContent=''
    $('dc-tasks').innerHTML=section('일일 루틴',p.routine,day,true)+section('선택일에 할 단계',p.due,day,true)+
      section('지난 미처리 · 최근 31일',p.older,day,p.older.length<=4)+section('다음 단계 예정',p.later,day)+section('처리 완료',p.finished,day)
    for(const el of $('dc-tasks').querySelectorAll('[data-task]')){
      const t=pool[+el.dataset.task]
      el.onclick=()=>{
        const i=pool.findIndex(x=>x.key===t.key)
        close()
        if(i<0)return
        const from=view
        edit(i)
        const modal=$('modal')
        if(modal.open)modal.addEventListener('close',()=>{
          if(selected===day&&view===from&&!modal.open&&!$('writer').open)open()
        },{once:true})
      }
    }
    try{
      const prior=await local(key)
      const books=await reconcile(day,prior)
      if(state!==s)return
      const extra=await DayRelations.audit(day,books,msg=>{if(state===s)$('dc-books').textContent=msg},()=>state!==s)
      if(state!==s)return
      books.push(...extra)
      const sites=[2,1,3,0].map(g=>{
        const group=books.filter(b=>b.g===g),ledger=group.find(b=>b.k==='ledger'&&!b.extra)
        const count=group.filter(b=>b.issues.length).length
        const status=count?'확인 필요 '+count+'건':'점검 항목 '+group.length+'건'
        return {g,group,ledger,count,status}
      }).filter(s=>s.group.length)
      $('dc-sites').innerHTML=sites.map(({g,ledger,count,status})=>{
        const v=ledger?.value
        const delta=v&&Number.isFinite(v.income)&&Number.isFinite(v.expense)?v.income-v.expense:null
        return `<button type="button" class="c${g}" data-site="${g}"><strong>${esc(groups[g])} ›</strong><span class="${count?'dc-flag':''}">${status}</span>
          ${delta!==null?'<span>순증감 '+(delta>0?'+':'')+money(delta)+'</span>':''}
          ${ledger?.external===false?'<span class="dc-flag">통장·수납 미확인</span>':''}</button>`
      }).join('')
      $('dc-books').innerHTML=sites.map(({g,group,status})=>{
        return `<section id="dc-site-${g}" tabindex="-1" class="dc-site c${g}"><h4>${esc(groups[g])}<span>${status}</span></h4>${group.map(b=>bookHTML(b,books.indexOf(b),day,repaired)).join('')}</section>`
      }).join('')
      for(const el of $('dc-books').querySelectorAll('[data-repair]')){
        const i=+el.dataset.repair
        el.onclick=()=>repair(books[i],i,day,s)
      }
      for(const el of $('dc-sites').querySelectorAll('[data-site]'))el.onclick=()=>{
        const dest=$('dc-site-'+el.dataset.site)
        dest.focus({preventScroll:true})
        dest.scrollIntoView({block:'start'})
      }
      for(const el of $('dc-books').querySelectorAll('[data-tax]')){
        const [i,j]=el.dataset.tax.split(',')
        const tax=books[i].taxes[j]
        el.onclick=()=>{close();ExcelLinks.launch(tax.id,true,false,day)}
      }
      for(const el of $('dc-books').querySelectorAll('[data-peer]')){
        const b=books[+el.dataset.peer]
        el.onclick=()=>{close();ExcelLinks.launch(b.peer.id,true,false,b.openDay||day)}
      }
      for(const el of $('dc-books').querySelectorAll('[data-book]')){
        const key=el.dataset.book
        const b=key.startsWith('item-')?books[Number(key.slice(5))]:books.find(x=>x.k===key)
        el.onclick=()=>{close();ExcelLinks.launch(b.src.id,true,false,b.openDay||day)}
      }
      const missing=books.filter(b=>b.issues.length).length
      const uncovered=sites.filter(x=>x.ledger?.external===false).map(x=>groups[x.g])
      const label=day>today?'예정일 미리보기':p.remaining||missing?'확인 필요':uncovered.length?'장부 점검 완료 · 증빙 확인 필요':'하루 점검 완료'
      const summary=label+' · 미처리 업무 '+p.count+'건 · 남은 단계 '+p.remaining+'개 · 확인할 장부 '+missing+'개'+
        (uncovered.length?' · 통장·수납 미확인 '+uncovered.join(', '):'')
      $('dc-state').textContent=summary
      if(label!=='하루 점검 완료')$('dc-state').className='dc-attention'
      $('dc-log').textContent=prior?'직전 기록 · '+prior.at+' · '+prior.summary:''
      if(repaired){
        const notice=$('dc-repaired')
        if(notice){
          notice.focus({preventScroll:true})
          notice.scrollIntoView({block:'center'})
        }else $('dc-log').textContent='교정 내용을 저장했습니다. 관리비 파일 연결을 다시 확인하세요.'
      }
      $('dc-save').disabled=day>today
      $('dc-save').onclick=async()=>{
        if(state!==s||day>today||s.repairing||$('dc-save').disabled)return
        $('dc-save').disabled=$('dc-refresh').disabled=true
        const at=new Date().toLocaleString('ko-KR',{timeZone:'Asia/Seoul'})
        try{
          const record={flow:true,at,summary}
          const proof={...prior?.proof}
          for(const b of books)if(!b.extra&&!b.issues.length&&b.stamp)proof[b.g===2?b.k:b.g+'-'+b.k]={id:b.src.id,stamp:b.stamp}
          if(Object.keys(proof).length)record.proof=proof
          await SheetStore.commit([[key,record]])
          if(state===s)$('dc-log').textContent='점검 기록 저장됨 · '+at
        }catch{if(state===s)$('dc-log').textContent='기기 저장 공간을 확인한 뒤 다시 시도하세요.'}
        finally{if(state===s)$('dc-save').disabled=$('dc-refresh').disabled=false}
      }
    }catch{
      if(state===s){
        $('dc-state').className='dc-attention'
        $('dc-state').textContent='장부 미확인 · 연결을 확인한 뒤 다시 점검하세요.'
        $('dc-books').textContent=(repaired?'교정 내용을 저장했습니다. ':'')+'장부를 읽는 중 문제가 생겼습니다.'
      }
    }finally{if(state===s)$('dc-refresh').disabled=false}
  }
  return {open}
})()
