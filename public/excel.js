const ExcelDesk=(()=>{
  const {inspect,kinds,profiles,defaults,split,records}=SheetPlan
  const tags={ok:'확인 완료',review:'검토 필요',fail:'대조 보류'}
  const sites=[2,1,3,0]
  const keyBtn=(text,key,method='settings',cls='xl-outline')=>btn(text,`ExcelDesk.${method}('${key}')`,cls)
  const fmt=n=>Number(n).toLocaleString('ko-KR')
  const site=g=>`<span class="xl-site c${g}">${color(g)}${esc(groups[g])}</span>`
  const dayLink=(d,v=0)=>`$('modal').close();view=${v};group=-1;go('${d}');window.scrollTo(0,0)`
  function docRow(r){
    const info=ExcelLinks.rows.get(r.id)||SheetStore.records.get(r.id)
    return `<div class="xl-doc">
      <div class="grow">${site(r.g)} <strong>${kinds[r.k]}</strong>
        <small>${esc(info?.name||'원본이 이 브라우저에 없습니다')} · ${r.ym}</small>
      </div>
      ${FormStudio.link(r)}
      <button class="${r.s==='review'?'xl-warn':'accent'}" onclick="${r.linked?'ExcelLinks.details':'ExcelInbox.editDoc'}('${r.id}')">${r.linked?'PC 연결':r.s==='ok'?'등록됨':tags[r.s]}　›</button>
    </div>`
  }
  function findApproval(key){
    return pool.find(t=>t.sheetKeys?.includes(key))
  }
  function card(a){
    const {key,plan:p}=a,task=findApproval(key)
    const alarm=p.hidden?'연결 해제':a.ok?'준비 완료':a.checks.join(' / ')
    const fileButtons=p.needs.map(k=>{
      const n=a.docs.filter(d=>d.k===k).length
      const status=!n?'missing':a.review.includes(k)?'review':'ok'
      return `<span class="xl-chip xl-${status}">${status==='ok'?'✓ ':!n?'＋ ':'! '}${kinds[k]}${n?' '+n+'개':' 미등록'}</span>`
    }).join('')
    let timeline=''
    if(task){
      timeline=`<div class="xl-steps">${task.days.map((d,i)=>
        `<button class="${i<task.p?'finished':i===task.p?'current':''}" onclick="${dayLink(d)}">
          <small>${md(d)}${i<task.p?' ✓':''}</small>${['준비','과장','이사장','처리'][i]}</button>`).join('')}</div>`
    }
    return `<section id="xl-${key}" class="xl-box xl-card${p.hidden?' xl-muted':''}">
      <div class="bar">${site(a.g)}<h3 class="grow">${a.name}</h3>${keyBtn(p.hidden?'다시 연결':'자료·일정 설정',key)}</div>
      <div class="xl-tags">${fileButtons}</div>
      <strong class="${a.ok?'accent':'xl-warn'}">${esc(alarm)}</strong>
      ${timeline}
      <div class="bar xl-controls">
        ${p.hidden?'':btn(md(p.day)+' 확인 일정 ↗',dayLink(p.day))}
        ${task?btn(task.done?'결재 완료':`결재 단계 ${task.p}/4 ›`,'edit('+pool.indexOf(task)+')','accent'):''}
        ${a.pair?keyBtn('다시 대조',key,'recalc'):''}
        ${a.result?keyBtn('대조 결과 보기',key,'results','primary'):''}
        ${FormStudio.links(a)}
      </div>
    </section>`
  }
  function viewBox(){
    return `<div class="xl-view">
      ${ExcelFolder.panel()}
      ${ManualSync.panel()}
      ${ExcelLinks.panel()}
      ${FormStudio.panel()}
      ${ExcelLinks.rows.size?`<details class="xl-box" ${ExcelInbox.pending||ExcelInbox.busy?'open':''}><summary>추가 자료를 사본으로 등록하기</summary>${ExcelInbox.viewBox()}</details>`:ExcelInbox.viewBox()}
      ${monthIndex()}
    </div>`
  }
  let offset=0,lastMonth=''
  function changePage(n){
    offset=Math.max(0,offset+n)
    $('xl-month-index').outerHTML=monthIndex()
    $('xl-month-files').scrollIntoView({block:'start'})
  }
  function monthIndex(){
    const ym=selected.slice(0,7)
    const matchesGroup=g=>group<0||g===group
    const plans=Object.keys(db.xplan).filter(k=>k.startsWith(ym+':')&&matchesGroup(split(k).g))
      .map(inspect).sort((a,b)=>Number(a.plan.hidden)-Number(b.plan.hidden)||Number(b.pair)-Number(a.pair)||Number(a.ok)-Number(b.ok))
    const docs=sites.filter(matchesGroup).flatMap(g=>records(ym,g))
    const local=ExcelLinks.docs().filter(r=>matchesGroup(r.g))
    docs.push(...local.filter(r=>r.ym===ym&&!db.excel[r.id]))
    if(lastMonth!==ym+group)offset=0
    lastMonth=ym+group
    const pages=Math.max(1,Math.ceil(docs.length/40))
    offset=Math.min(offset,pages-1)
    const enabled=plans.filter(a=>!a.plan.hidden)
    const periods=[...new Set([...Object.keys(db.xplan).map(k=>k.slice(0,7)),...local.map(r=>r.ym)])].sort().reverse()
    return `<div id="xl-month-index" class="xl-view">
      <div class="bar xl-line"><h2 class="grow">${+ym.slice(5)}월 자료 점검</h2>
        ${periods.length?`<select aria-label="등록한 달로 이동" onchange="if(this.value){group=-1;go(this.value+'-01')}"><option value="">등록한 달</option>${periods.map(v=>`<option>${v}</option>`).join('')}</select>`:''}
        <button class="xl-outline" onclick="ExcelDesk.addPlan()">＋ 확인 업무</button></div>
      <div class="xl-counts">${[['등록 파일',docs.length],['미등록 자료',enabled.reduce((n,a)=>n+a.missing.length,0)],['검토할 업무',enabled.filter(a=>!a.ok).length],['준비 완료',enabled.filter(a=>a.ok).length]].map(([n,v])=>`<div>${n}<b>${v}</b></div>`).join('')}</div>
      ${plans.length?`<div class="xl-cards">${plans.map(card).join('')}</div>`:
        `<section class="xl-box xl-empty"><h3>공유 일정에 자료 연결하기</h3>
        <p>PC에 등록한 파일은 바로 작성할 수 있습니다. 공개 일정에도 표시하려면 파일명에서 일정에 연결을 선택하세요. 파일명과 금액은 PC에 남습니다.</p>
        <button class="accent" onclick="ExcelDesk.addPlan()">자료가 오기 전에 확인 일정부터 만들기 →</button></section>`}
      <section class="xl-box" id="xl-month-files">
        <div class="bar"><h3 class="grow">등록한 자료 · ${docs.length}개</h3><button class="xl-outline" onclick="ExcelInbox.clear()">이 기기 자료 지우기</button></div>
        <p>자료 옆 상태를 눌러 분류를 바꾸거나 등록을 삭제할 수 있습니다. 대조에는 종류별로 가장 최근에 등록한 장부를 사용합니다. 한 사업장·월의 여러 은행은 원장 한 파일에서 시트로 구분해 주세요.</p>
        ${pages>1?`<div class="bar"><button onclick="ExcelDesk.changePage(-1)" ${offset?'':'disabled'}>이전</button>${offset+1} / ${pages}<button onclick="ExcelDesk.changePage(1)" ${offset+1<pages?'':'disabled'}>다음</button></div>`:''}
        ${docs.slice(offset*40,(offset+1)*40).map(docRow).join('')||'<p>선택한 사업장과 월에 등록된 자료가 없습니다.</p>'}
      </section>
      <details class="xl-box"><summary>대조 기준과 자료 보관 방법</summary>
      <p>입금은 은행별 11개 열, 현금은 5개 열을 대조합니다. 정산 구역이 없는 단순 표는 입금일·입금자·금액 3개 열이 양쪽에 있을 때 비교합니다. 시트 구조나 은행이 다르면 연동되지 않을 수 있습니다.</p>
      <p>자료 등록과 입금 대조에는 엑셀에 저장된 계산값을 사용합니다. 양식 작성에서는 지원하는 산식만 다시 계산하며 매크로는 실행하지 않습니다. 작성본을 Excel에서 열어 수식과 인쇄 범위를 확인하세요.</p>
      <p>업무 폴더를 한 번 연결하면 하위 폴더까지 자동으로 찾습니다. 자주 쓰는 장부의 파일명을 눌러 오늘 실행에 고정하세요. 일정에도 표시하려면 파일 설정의 일정에 연결을 누르세요. 폴더 안 파일은 자동으로 공개 일정에 등록되지 않습니다.</p>
      <p>폴더 전체 등록은 개수 제한이 없습니다. 편집은 각 32MB 이하의 XLS·XLSX·XLSM을 지원합니다. 암호로 잠긴 문서는 열지 않습니다. 브라우저의 사이트 데이터를 지우면 연결 정보·백업·임시 입력이 사라집니다. PC의 업무 파일은 유지됩니다.</p>
      <p>결재 단계는 사람이 직접 확인합니다. 파일을 등록해도 결재나 지급이 자동 완료되지 않습니다.</p></details>
    </div>`
  }
  function addPlan(){
    show('확인 업무 추가',`<form id="xl-add"><p>${selected.slice(0,7)} 귀속 자료 · 기존 업무가 있으면 설정을 엽니다.</p>
      <label>사업장<select id="xl-newsite">${sites.map(g=>`<option value="${g}" ${group===g?'selected':''}>${esc(groups[g])}</option>`).join('')}</select></label>
      <label>확인 업무<select id="xl-newprofile">${Object.entries(profiles).map(([k,v])=>`<option value="${k}">${v[0]}</option>`).join('')}</select></label>
      <button class="primary">다음</button></form>`)
    $('xl-add').onsubmit=e=>{
      e.preventDefault()
      settings(selected.slice(0,7)+':'+$('xl-newsite').value+':'+$('xl-newprofile').value)
    }
  }
  function settings(key){
    if(ExcelInbox.busy)return
    const {ym,g,code}=split(key),def=defaults(key),plan=db.xplan[key]||def
    const fields=Object.entries(kinds).map(([k,label])=>`<label><input type="checkbox" name="needed" value="${k}" ${plan.needs.includes(k)?'checked':''}> ${label}</label>`).join('')
    show(profiles[code][0]+' · 자료와 일정',`<p>${site(g)} · ${ym} 귀속</p><form id="xl-plan">
      <label>자료 확인일<input required type="date" id="xl-day" value="${plan.day}" min="1900-01-01" max="9998-12-31"></label>
      <label>결재 처리 기준일 <small>비워 두면 확인 업무만 표시합니다.</small><input type="date" id="xl-due" value="${plan.due}" min="1900-01-01" max="9998-12-31"></label>
      <p class="accent" id="xl-before"></p>
      <fieldset class="xl-needs"><legend>이달에 필요한 자료</legend>${fields}</fieldset>
      <p>체크한 자료가 없으면 미등록으로 표시합니다. 등록한 파일은 유지됩니다. 기존 결재와 연동된 경우 해당 업무에서 결재 단계를 관리하세요.</p>
      <div class="bar">${db.xplan[key]&&!plan.hidden?'<button type="button" id="xl-unlink" class="late">일정 연결 해제</button>':''}<span class="grow"></span><button class="primary">${plan.hidden?'다시 연결':'저장'}</button></div>
    </form>`)
    function dates(){
      const d=$('xl-due').value
      if(!d){$('xl-before').textContent='';return}
      for(let i=-1;i<=1;i++)estimate(+d.slice(0,4)+i)
      const days=stepDates(before(d),true)
      $('xl-before').textContent=days.map((v,i)=>md(v)+' '+['준비','과장','이사장','처리'][i]).join(' → ')
    }
    dates();$('xl-due').oninput=dates
    if($('xl-unlink'))$('xl-unlink').onclick=()=>{
      if(confirm('이달의 엑셀 확인 일정과 자동 생성한 결재 일정을 숨길까요? 기존 직접 등록한 업무는 그대로 남습니다.')){
        db.xplan[key]={...plan,hidden:true};save()
      }
    }
    $('xl-plan').onsubmit=e=>{
      e.preventDefault()
      const needs=new FormData(e.currentTarget).getAll('needed')
      if(!needs.length)return alert('필요한 자료를 하나 이상 선택하세요.')
      const day=$('xl-day').value,due=$('xl-due').value
      if(![day,due].every(v=>!v||Math.abs((date(v)-date(ym+'-01'))/86400000)<63))return alert('귀속월 시작일에서 두 달 이내의 날짜를 선택하세요.')
      if(group!==g)group=-1
      db.xplan[key]={day,due,needs}
      if(db.edits['xa:'+key]?.deleted)delete db.edits['xa:'+key]
      save()
    }
  }
  function jump(key){
    const {ym,g}=split(key)
    $('modal').close();group=g
    selected=ym===selected.slice(0,7)?selected:ym+'-01';page(6)
    $('xl-'+key)?.scrollIntoView({block:'center'})
  }
  function review(key){
    const a=inspect(key)
    show(a.name,`<p>${site(a.g)} ${a.ym} 귀속 · 자료 확인 ${md(a.plan.day)}</p>
      <h3 class="${a.ok?'accent':'xl-warn'}">${esc(a.checks.join(' / ')||'자료 확인 완료')}</h3>
      ${a.result?keyBtn('대조 결과 보기',key,'results','primary'):''}
      ${a.docs.filter(r=>a.plan.needs.includes(r.k)).map(docRow).join('')}
      <div class="bar xl-controls">${FormStudio.links(a)}${keyBtn('자료·일정 설정',key)}${keyBtn('엑셀 자료 열기',key,'jump','primary')}</div>`)
  }
  function stageInfo(t){
    return (t.sheetKeys||[]).map(key=>{
      const a=inspect(key)
      return `<button type="button" class="xl-inline" onclick="ExcelDesk.review('${key}')">${esc(a.checks.join(' / ')||'엑셀 자료 준비 완료')}　›</button>`
    }).join('')
  }
  function reminders(d){
    const end=view===1?add(d,6-dow(d)):view===2?add(month(d,1),-1):d
    const start=view===1?add(d,-dow(d)):view===2?month(d):d
    const list=items.filter(t=>!t.done&&t.sheetKeys&&t.next<=end&&t.d>=start)
    if(!list.length)return ''
    return `<div class="xl-alert"><b>엑셀 결재 준비 · ${list.length}건</b>${list.map(t=>btn(`${md(t.next)} ${esc(t.title)} · ${esc(t.steps[t.p])} ›`,'edit('+pool.indexOf(t)+')')).join('')}</div>`
  }
  async function results(key){
    const a=inspect(key),curr=a.result
    if(!curr)return
    const local=await SheetStore.get(curr.id).catch(()=>null)
    if(!local)return show('입금 대조',`<p>상태 · ${tags[curr.s]}</p><p>상세 행은 대조한 브라우저에만 저장됩니다. 이 기기에서 보려면 원장과 병원비 장부를 함께 등록하세요.</p>${keyBtn('자료 열기',key,'jump','primary')}`)
    const reports=local.results
    const labels={hana:'하나은행',kb:'국민은행',cash:'현금',general:'입금'}
    let channel=Math.max(0,reports.findIndex(x=>x.focus.diff?.length))
    const flagText=x=>x[4]===3?'0과 대시':x[4]===2?'공란·0 행':x[4]===1?'0과 공란':!x[1]?'병원비만':!x[2]?'원장만':'세부 차이'
    show('입금 대조 결과',`<p>${site(a.g)} ${a.ym} 귀속 · ${tags[curr.s]}</p>
      <div class="bar"><label>계좌·항목<select id="xl-channel">${reports.map((r,i)=>`<option value="${i}" ${i===channel?'selected':''}>${labels[r.ch]} · ${r.focus.reason?'기간·자료 확인':'이달 차이 '+fmt(r.focus.diff.length)+'건'}</option>`).join('')}</select></label>
      <label>대조 범위<select id="xl-scope"><option value="focus">${a.ym} 한 달</option><option value="all">전체 공통 기간</option></select></label></div>
      <div id="xl-diff"></div>
      <p>전체 공통 기간은 두 장부의 기록이 겹치는 날짜만 비교합니다. 귀속월은 한쪽만 기록한 날짜도 포함합니다. 차이는 미수나 누락을 확정하지 않습니다.</p>
      <div class="bar">${curr.s==='fail'?'':`<button class="primary" id="xl-ack">${curr.s==='ok'?'검토 다시 열기':'이달 대조 검토 완료'}</button>`}
      ${keyBtn('자료 열기',key,'jump')}</div>`)
    let pageNo=0,filter='우선 확인',q=''
    function draw(){
      const r=reports[+$('xl-channel').value],x=r[$('xl-scope').value]
      const names=[a.sources[r.ch==='cash'?2:0],a.sources[1]].map(id=>ExcelLinks.rows.get(id)?.name||SheetStore.records.get(id)?.name||'장부')
      const files=`<p>${esc(names[0])} · ${esc(r.from)}<br>↔ ${esc(names[1])} · ${esc(r.to)}</p>`
      if(x.reason){$('xl-diff').innerHTML=files+`<p class="xl-warn">${esc(x.reason)}</p>`;return}
      const n=x.diff.filter(t=>!t[4]).length
      $('xl-diff').innerHTML=files+`<p>${x.lo} ~ ${x.hi}<br>원장 ${fmt(x.m)}행 · 병원비 ${fmt(x.n)}행</p>
        <div class="xl-counts"><div>일치<b>${fmt(x.same)}</b></div><div>0·대시<b>${fmt(x.fmt)}</b></div>
        <div>세부 차이<b>${fmt(x.fuzzy)}</b></div><div>짝 미확인<b>${fmt(x.left+x.right)}</b></div></div>
        <small>차이 열은 병원비 장부 기준입니다. 먼저 확인할 항목은 공란과 표기 차이를 제외한 ${fmt(n)}건입니다.</small>
        <div class="bar"><label>표시할 항목<select id="xl-flt">${['우선 확인','전체 차이','세부 차이','원장만','병원비만','0과 대시','0과 공란','공란·0 행'].map(s=>`<option ${s===filter?'selected':''}>${s}</option>`).join('')}</select></label>
        <label>날짜로 찾기<input type="search" placeholder="예) 12-24" id="xl-q" value="${esc(q)}"></label></div><div id="xl-rows"></div>`
      function rows(){
        const list=x.diff.filter(t=>(filter==='전체 차이'||filter==='우선 확인'&&!t[4]||flagText(t)===filter)&&t[0].includes(q))
        const pages=Math.max(1,Math.ceil(list.length/25))
        $('xl-rows').innerHTML=list.length?`<div class="xl-scroll"><table class="xl-table"><tr><th>일자</th><th>구분</th><th>원장 행</th><th>병원비 행</th><th>차이 열</th></tr>
          ${list.slice(pageNo*25,pageNo*25+25).map(t=>`<tr><td>${esc(t[0])}</td><td>${flagText(t)}</td><td>${t[1]||'–'}</td><td>${t[2]||'–'}</td><td>${esc(t[3]||'–')}</td></tr>`).join('')}</table></div>
          <div class="bar"><button id="xl-prev" ${pageNo?'':'disabled'}>이전</button><small class="grow">${fmt(list.length)}건 · ${pageNo+1}/${pages}</small>
          <button id="xl-next" ${pageNo+1<pages?'':'disabled'}>다음</button></div>`:'<p>해당 조건의 차이가 없습니다.</p>'
        if(list.length){$('xl-prev').onclick=()=>{pageNo--;rows()};$('xl-next').onclick=()=>{pageNo++;rows()}}
      }
      $('xl-flt').onchange=e=>{filter=e.target.value;pageNo=0;rows()}
      $('xl-q').oninput=e=>{q=e.target.value;pageNo=0;rows()}
      rows()
    }
    $('xl-channel').onchange=$('xl-scope').onchange=()=>{filter='우선 확인';q='';pageNo=0;draw()}
    if($('xl-ack'))$('xl-ack').onclick=()=>{
      if(curr.id!==db.xmatch[a.bucket]?.id)return alert('장부가 변경됐습니다. 다시 열어 확인하세요.')
      if(curr.s==='review'&&!confirm('이달의 모든 계좌와 현금 항목을 검토했나요? 차이 내역은 계속 볼 수 있습니다.'))return
      db.xmatch[a.bucket]={...curr,s:curr.s==='ok'?'review':'ok'};save()
    }
    draw()
  }
  return {viewBox,monthIndex,changePage,addPlan,settings,jump,review,stageInfo,reminders,results,recalc:ExcelInbox.recalc}
})()
