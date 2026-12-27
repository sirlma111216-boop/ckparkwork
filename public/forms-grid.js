class FormGrid {
  constructor(root,back,close){
    Object.assign(this,{root,back,close,worker:new Worker('forms-worker.js'),edits:new Map(),manual:[],section:'',query:'',page:0,dirty:false,working:false})
    this.view=new SheetView(this)
  }
  dispose(){this.view.dispose();this.auto?.dispose();clearTimeout(this.timer);this.worker.terminate()}
  request(initial){
    return new Promise((resolve,reject)=>{
      const timeout=setTimeout(()=>{this.worker.terminate();reject(Error('분석 시간이 초과됐습니다. 자료 선택 화면으로 돌아가 참고 장부를 줄여 주세요.'))},120000)
      this.worker.onmessage=({data})=>{if(data.token)return;clearTimeout(timeout);if(data.error)reject(Error(data.error));else resolve(data.model)}
      this.worker.onerror=()=>{clearTimeout(timeout);reject(Error('작성 도구를 불러오지 못했습니다. 화면을 새로고침하세요.'))}
      this.worker.postMessage({...initial,preview:this.preview||'',sheet:this.sheet||'',cleanMonth:!!this.cleanMonth,manual:this.manual,ranges:this.view.rows.ranges,edits:Array.from(this.edits.values())})
    })
  }
  async open(input,draftId,draft,title){
    this.input=input;this.draftId=draftId;this.title=title
    this.sheet=input.startSheet
    await this.view.rows.load()
    if(draft){
      this.cleanMonth=!!draft.cleanMonth
      this.edits=new Map(draft.changes)
      this.sheet=draft.sheet
      this.manual=draft.manual
    }
    this.model=await this.request(input)
    this.sheet=this.model.sheet
    if(!draft)await this.prepareCopy()
    if(input.linkId){
      this.dirty=false
      this.auto=new FormAutoSave(this,draft)
      this.related=new RelatedBooks(this)
      await this.related.init()
      if(input.code==='ledger'&&input.g===2&&!this.model.historic&&!this.model.generic){
        this.flow=new FlowSync(this)
        await this.flow.init()
      }
    }else if(draft?.linked)this.recovery={linked:true,expected:draft.expected,original:draft.original,day:input.day}
    this.paint()
    this.root.scrollTop=0
  }
  get cells(){
    const cells=new Map()
    for(const s of this.model.sections)for(const row of s.rows)for(const cell of row)
      if(cell?.addr&&!cells.has(this.key(cell)))cells.set(this.key(cell),cell)
    return cells
  }
  key(c){return JSON.stringify([c.sheet,c.addr])}
  fixedDate(c){
    return !!this.model.copyTo&&c.sheet===this.sheet&&
      (this.input.code==='report'?c.addr==='E5':this.input.code==='ledger'&&
       (this.model.copyTo.match(/^\d{4}\.\d{2}$/)?c.addr==='A5':c.addr==='D3'))
  }
  display(v){return typeof v==='number'?v.toLocaleString('ko-KR',{maximumFractionDigits:8}):String(v??'')}
  raw(c,v){
    if(v===''||v==null)return ''
    if(c.type==='time'){
      const m=String(v).trim().match(/^([01]?\d|2[0-3]):([0-5]\d)(?::([0-5]\d))?$/)
      if(!m)throw Error(c.addr+'에 시각을 09:30 형식으로 입력하세요.')
      return (+m[1]*3600+ +m[2]*60+Number(m[3]||0))/86400
    }
    if(c.type==='number'){
      const s=String(v).replaceAll(',','').trim()
      if(!/^[+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?$/i.test(s)||!Number.isFinite(+s))throw Error(c.addr+'에 유효한 숫자를 입력하세요.')
      return +s
    }
    if(c.type==='date'){
      if(typeof v==='number')return v
      const t=Date.parse(v)
      if(!Number.isFinite(t)||!/^\d{4}-\d\d-\d\d$/.test(v)||new Date(t).toISOString().slice(0,10)!==v)throw Error(c.addr+'의 날짜를 확인하세요.')
      return (t-Date.UTC(1899,11,30))/86400000-(this.model.old?1462:0)
    }
    return String(v)
  }
  set(c,value,source){
    if(c.locked)return
    const key=this.key(c),raw=this.raw(c,value)
    const newCell=this.model.copyTo&&c.sheet===this.model.sheet&&this.model.clearOnCopy?.includes(c.addr)
    if(!newCell&&String(c.original??'')===String(value??''))this.edits.delete(key)
    else this.edits.set(key,{sheet:c.sheet,addr:c.addr,type:c.type,raw,value,original:c.original,source})
    this.dirty=true
  }
  async addLedgerAccount(choice,result,role,site){
    const layout=this.model.fundLayout
    const tag=choice.tag,day=this.input.day
    if(!layout||this.input.siteConflict||!/\.(xlsx|xlsm)$/i.test(this.input.file.name)||this.preview||
       this.working||this.auto?.running||this.auto?.blocked||this.model.paper.damaged)
      throw Error('저장을 마친 뒤 편집 가능한 XLSX 경리일보에서 다시 시도하세요.')
    const key=v=>String(v).replace(/\s/g,'')
    const id=v=>site?key(v).replace(/새마을금고/g,'새마을').replace(/은행|[()]/g,''):key(v).split('(')[0]
    const funds=m=>m.sections.find(s=>s.title==='계정별 자금 현황')?.rows.filter(r=>r[2]?.addr)||[]
    if(!id(tag)||/합계|총계|예금계|가용현금/.test(key(tag))||choice.custom&&funds(this.model).some(r=>id(r[0])===id(tag)))
      throw Error('기존 계좌와 구분할 수 있는 계좌명을 입력하세요.')
    const addFunds=[]
    if(choice.append)addFunds.push({site,at:result.r,detail:layout[role].first,tag})
    if(choice.custom)addFunds.push({site,at:layout.at,slot:layout.slot,tag})
    const shift=choice.custom&&!layout.slot?1:0
    const sheet=this.model.copyTo||this.model.sheet
    const row=result.r+shift
    const old=this.worker
    const next=Object.create(this)
    this.working=true
    clearTimeout(this.timer)
    clearTimeout(this.auto?.timer)
    const panel=this.root.querySelector('#sh-picker')
    panel.inert=true
    try{
      // Materialize the current draft in memory. No disk write until a fresh
      // worker has parsed the new structure and verified the posting.
      const blob=await FormExport.create(this.input.file,{...this.changes(),addFunds})
      const file=new File([blob],this.input.file.name,{type:blob.type})
      Object.assign(next,{worker:new Worker('forms-worker.js'),input:{...this.input,file},sheet,cleanMonth:false,
        edits:new Map(),manual:[],dirty:false})
      for(const {c,value} of result.changes){
        const addr=c.addr.replace(/\d+$/,row)
        next.set({sheet,addr,type:c.type,original:''},value,'직접 입력')
      }
      const model=await next.request(next.input)
      const account=funds(model).find(r=>id(r[0])===id(tag))
      const target=account?.[role==='income'?2:3]
      const posted=model.derivedEdits?.find(e=>e.addr===target?.addr&&e.sheet===sheet)
      const amount=next.edits.get(next.key({sheet,addr:(site?'S':'G')+row}))?.raw
      const pos=target?.addr.slice(1)
      const balance=model.formulaCache?.[(site?'S':'G')+pos]
      if(!posted||!Number.isSafeInteger(amount)||posted.raw!==(Number(target.original)||0)+amount||
        !Number.isSafeInteger(balance)||choice.custom&&balance!==(role==='income'?amount:-amount)||
        model.sheet!==sheet||model.copyTo||model.generic||model.historic||model.paper.damaged||
        !model.rowGroups.some(g=>g.role===role&&g.rows.includes(row)))
        throw Error('계좌별 합산을 확인할 수 없어 추가하지 않았습니다. 기존 거래와 자금현황을 대조하세요.')
      if(!panel.open||this.auto?.disposed||this.input.day!==day)throw Error('입력 창이 닫혔습니다.')
      panel.close()
      old.terminate()
      Object.assign(this,{worker:next.worker,input:next.input,sheet,edits:next.edits,manual:[],cleanMonth:false,
        model,dirty:true,needsRefresh:false,working:false})
      this.auto?.changed()
      this.paint()
      this.view.go(target.addr)
    }finally{
      if(next.worker!==this.worker)next.worker.terminate()
      panel.inert=false
      this.working=false
      if(this.auto?.pending&&!this.auto.timer)this.auto.timer=setTimeout(()=>this.auto.flush(),950)
    }
  }
  async prepareCopy(){
    if(!this.model.copyTo)return
    for(const c of this.cells.values()){
      if(c.locked||c.suggest===undefined||c.sheet!==this.sheet)continue
      const date=this.fixedDate(c)
      if(this.input.linkId&&this.input.code==='ledger'&&typeof c.suggest==='number'&&/^(직전 장부 같은 계정 이월|잔액 이월 합계|직전 월 시트 잔액|직전 월 계좌 합계)$/.test(c.reason)){
        this.set(c,c.suggest,'잔액 이월');continue
      }
      if(date||c.original!==''&&(!this.model.clearOnCopy||this.model.clearOnCopy.includes(c.addr)))
        this.set(c,date?c.suggest:(c.copyDefault??''),date?'작성일':c.copyDefault?'항목 유지':'이전 자료 비움')
    }
    if(this.edits.size)this.model=await this.request()
  }
  async recalc(fn){
    if(this.working)return
    clearTimeout(this.timer)
    this.working=true
    const position=this.root.scrollTop,prev=new Map(this.edits)
    const oldSheet=this.sheet,oldManual=this.manual,oldModel=this.model,wasDirty=this.dirty,preview=this.preview
    try{
      this.root.querySelector('.fs-work').inert=true
      $('fs-progress').textContent='다시 검산 중…'
      if(fn)await fn()
      this.model=await this.request()
      this.sheet=this.model.sheet
      if(oldSheet!==this.sheet)await this.prepareCopy()
      this.needsRefresh=false
      if(this.auto&&fn&&oldSheet===this.sheet&&JSON.stringify([...this.edits])!==JSON.stringify([...prev]))this.auto.changed()
      this.paint()
      this.root.scrollTop=position
      return true
    }catch(e){
      this.edits=prev;this.sheet=oldSheet;this.manual=oldManual;this.preview=preview
      this.model=oldModel;this.dirty=wasDirty
      this.paint();this.root.scrollTop=position
      alert(e.message)
      return false
    }finally{this.working=false}
  }
  status(){
    const el=$('fs-progress')
    if(el){
      const prepared=this.model.copyTo?[...this.edits.values()].filter(e=>['잔액 이월','작성일','항목 유지','이전 자료 비움'].includes(e.source)).length:0
      const count=this.edits.size-prepared
      el.textContent=(prepared?'새 시트 자동 준비 '+prepared+'칸 · ':'')+(count?count+'칸 변경':'입력 대기')+(this.dirty&&!this.auto?' · 미저장':'')
    }
    if(this.auto)this.auto.status(this.auto.message)
  }
  changes(m=this.model,edits=[...this.edits.values()]){
    if(m.derivedEdits?.length)edits=edits.concat(m.derivedEdits)
    return {edits,sheet:m.sheet,copyTo:m.copyTo,formulaCache:m.formulaCache,clearOnCopy:m.clearOnCopy,resetMonth:this.cleanMonth?m.resetMonth:undefined,rowVisibility:m.rowVisibility,formulaCaches:m.formulaCaches}
  }
  paint(){
    this.view.remember()
    const m=this.model,all=this.cells
    this.cellList=[...all.values()]
    this.pending=this.cellList.filter(c=>!c.locked&&c.suggest!==undefined&&String(c.suggest)!==String(c.value))
    const notes=[...new Set(m.notes||[])],issues=[...new Set(m.issues||[])]
    const start=this.auto&&['ledger','report'].includes(this.input.code)?Math.max(0,m.sections.findIndex(s=>s.title===(this.input.code==='ledger'?'계정별 자금 현황':'수입 보고'))):0
    const income=this.flow?m.sections.findIndex(s=>s.title==='수입 명세'):-1
    if(!this.section||!this.sectionsFor().some(s=>s.id===this.section))this.section=income>=0?'s'+income:this.pending.length?'suggest':'s'+start
    const sheetOptions=m.sheets.map((s,i)=>`<option value="${i}" ${m.sheet===s?'selected':''}>${esc(s)}</option>`).join('')
    const inputs=this.input.refs.map(r=>r.file.name)
    this.root.innerHTML=`<div class="fs-top">
      <button class="xl-outline" id="fs-back">${this.auto?'작성일·자료':'‹ 자료'}</button>
      <div class="grow"><small>${esc(groups[this.input.g])} · ${this.input.day}</small><h2 title="${esc(this.input.file.name)}">${esc(this.input.file.name)}</h2></div>
      <div class="sh-modes"><button id="sh-native">원본 양식</button><button id="sh-tools">검산·자동 작성${issues.length?' ('+issues.length+')':''}</button></div>
      <button id="fs-close" aria-label="작성 닫기">닫기 ✕</button>
      </div>
      <div class="fs-inner fs-work${this.auto?' lk-work':''}">
        ${m.staleMonth&&!this.cleanMonth&&!m.paper.preview?'<div class="period-warn" role="status"><span>전월과 같은 거래 '+m.staleMonth.rows+'행이 이번 달 장부에 남아 있습니다.</span><button type="button" id="fs-clean-month">전월 복사 내역 확인</button></div>':''}
        <div id="sh-host"></div>
        <div id="sh-support">
        ${this.recovery?'<p class="fs-tip">외부 변경 감지 · 임시 입력 사본입니다. 이 화면에서는 PC 원본에 쓰지 않습니다. 사본을 보관한 뒤 최신 장부와 대조하세요.</p>':''}
        <div class="fs-tools"><div class="grow"><strong>${this.auto?'PC 원본에 자동 저장 · ':''}${esc(this.auto?this.input.path:this.input.file.name)}</strong>
        ${this.auto?'<small>Excel에서는 이 장부를 닫아 두세요.</small>':''}
        <small>참고 자료 ${inputs.length}개${inputs.length?' · '+esc(inputs.join(' · ')):''}</small></div>
        <label>${m.copyTo?'복제 기준':'작성 시트'}<select id="fs-sheet">${sheetOptions}</select></label></div>
        ${this.flow?'<section id="flow-panel" aria-label="연관 장부 자동 반영"></section>':''}
        ${m.copyTo?`<p class="fs-tip"><b>${esc(m.sheet)} → ${esc(m.copyTo)} 새 시트</b>　이전 거래를 비우고 날짜를 바꿉니다. ${this.auto?'첫 입력이나 지금 저장을 누르면 PC에 반영됩니다.':''}${this.auto&&this.input.code==='ledger'?' 확인된 전일·전월 잔액을 이월했습니다.':''}</p>`:''}
        ${m.stats?.length?`<div class="fs-stats">${m.stats.map(([k,v,u])=>`<div><small>${esc(k)}</small><strong>${esc(this.display(v))}</strong> ${esc(u)}</div>`).join('')}</div>`:''}
        ${issues.length?`<details class="fs-issues" ${this.issuesOpen??(this.auto?!m.sections.length:issues.length<=3)?'open':''}><summary>확인할 항목 ${issues.length}건 · ${esc(issues[0].slice(0,85))}</summary><ul>${issues.map(t=>`<li>${esc(t)}</li>`).join('')}</ul></details>`:''}
        ${notes.length?`<details class="fs-notes"><summary>계산 기준과 참고사항 · ${notes.length}건</summary><ul>${notes.map(t=>`<li>${esc(t)}</li>`).join('')}</ul></details>`:''}
        <div class="fs-actions"><button id="fs-fill" class="primary" ${!this.pending.length?'disabled':''}>자동 작성 · ${this.pending.length}칸</button>
        <button class="xl-outline" id="fs-add-cell">＋ 직접 입력</button><button id="fs-update" class="xl-outline">다시 검산</button>
        <button id="fs-reset">${this.auto?'이전 상태로':'입력 초기화'}</button></div>
        <div id="fs-section"></div>
        <p>수식 셀과 병합된 보조 칸은 보호합니다. 제안은 원본과 금액·기간을 대조한 뒤 반영하세요. 임시 저장과 파일 생성은 이 기기에서만 처리합니다.</p>
        </div>
      </div>
      <div class="fs-bottom"><div class="grow"><small id="fs-progress" role="status"></small>${this.auto?'<strong role="status" id="lk-state"></strong>':''}${this.flow?'<small id="flow-foot"></small>':''}</div>
      ${this.related?'<button type="button" id="rel-open" class="xl-outline"></button><dialog id="rel-detail" aria-label="연관 문서 반영 결과"></dialog>':''}
      <button id="fs-save" class="${this.auto?'primary':'xl-outline'}">${this.auto?'지금 저장':'임시 저장'}</button><button id="fs-download" class="${this.auto?'xl-outline':'primary'}">${this.auto?'사본 ↓':'엑셀 내려받기 ↓'}</button></div>`
    this.status()
    this.flow?.paint()
    this.related?.mount()
    const box=this.root.querySelector('.fs-issues')
    if(box)box.ontoggle=()=>this.issuesOpen=box.open
    $('fs-close').onclick=this.close
    if($('fs-clean-month'))$('fs-clean-month').onclick=async()=>{
      if(this.working||this.auto?.running||this.auto?.pending)return alert('입력한 내용을 저장한 뒤 다시 확인하세요.')
      const {previous,rows,clear}=m.staleMonth
      const lines=[...new Set(clear.map(a=>a.match(/\d+$/)?.[0]).filter(Boolean))].sort((a,b)=>a-b).join(', ')
      if(!confirm(m.sheet+' 시트에서 '+previous+'와 일치하는 전월 거래 '+rows+'행을 비우고 잔액과 합계를 다시 계산할까요?\n행 번호 '+lines+'\n이번 달 입력과 전월 시트는 유지됩니다.'+(this.auto?' 저장 전 사본을 자동 보관합니다.':'')))return
      this.cleanMonth=true
      if(!await this.recalc()||!this.model.resetMonth?.length){
        this.cleanMonth=false
        return alert('현재 복제 내역을 확정하지 못했습니다. 원본과 날짜를 확인하세요.')
      }
      this.dirty=true
      if(this.auto){this.auto.changed();await this.auto.flush(true)}
      else this.status()
    }
    $('fs-back').onclick=async()=>{
      if(this.auto){if(await this.auto.finish())this.back();return}
      if(!this.working&&(!this.dirty||confirm('저장하지 않은 변경을 버리고 자료를 다시 선택할까요?')))this.back()
    }
    $('fs-sheet').onchange=e=>{
      const sheet=m.sheets[+e.target.value]
      const reset=m.copyTo||['ledger','report'].includes(this.input.code)
      if(this.cleanMonth||this.auto&&(this.auto.pending||this.auto.running||reset&&this.auto.written)){
        e.target.value=m.sheets.indexOf(m.sheet)
        return alert('저장 완료 후 위의 작성일·자료에서 날짜를 바꿔 주세요.')
      }
      if(reset&&this.edits.size){
        if(!confirm('기준 시트를 바꾸면 현재 작성 중인 일보 입력은 초기화됩니다. 계속할까요?')){e.target.value=m.sheets.indexOf(m.sheet);return}
      }
      this.recalc(()=>{
        this.preview=''
        if(reset){this.edits.clear();this.manual=[];this.dirty=false}
        this.sheet=sheet;this.resetTable()
      })
    }
    $('fs-save').onclick=()=>{
      if(!this.auto)return this.save()
      if(!this.auto.pending&&!this.auto.written&&m.copyTo)this.auto.changed()
      if(this.auto.pending)this.auto.flush(true)
      else this.auto.status(this.auto.written?'PC 저장 완료':'변경한 내용이 없습니다.')
    }
    $('fs-download').onclick=()=>this.export()
    $('fs-update').onclick=()=>this.recalc()
    $('fs-fill').onclick=()=>this.apply()
    $('fs-reset').onclick=async()=>{
      if(this.auto){
        if(this.working||this.auto.running||!confirm('편집기를 열기 직전의 엑셀 파일로 되돌릴까요? 이번에 PC에 쓴 변경도 되돌립니다.'+(this.flow?.undo.size||this.related?.undo.size?' 이번에 반영한 연관 장부도 함께 되돌립니다.':'')))return
        this.working=true
        try{
          clearTimeout(this.auto.timer)
          if(this.auto.written)await ExcelLinks.write(this.input.linkId,this.auto.expected,this.input.file,this.input.day,this.input.refIds)
          if(this.flow?.undo.size)await this.flow.restore()
          if(this.related)await this.related.restore()
          await SheetStore.commit([],[this.draftId])
          this.back()
        }catch(e){alert(e.message)}finally{this.working=false}
        return
      }
      if(this.working||!confirm('이 파일과 작성일의 임시저장 및 수정값을 지우고 원본 기준으로 다시 불러올까요?'))return
      clearTimeout(this.timer)
      this.working=true
      this.root.querySelector('.fs-work').inert=true
      try{
        await SheetStore.commit([],[this.draftId])
        this.cleanMonth=false;this.edits.clear();this.manual=[];this.resetTable()
        this.model=await this.request();this.dirty=false;this.needsRefresh=false
        await this.prepareCopy();this.paint()
      }catch(err){alert('초기화하지 못했습니다. 다시 시도하세요.')}
      finally{this.working=false;this.root.querySelector('.fs-work').inert=false}
    }
    $('fs-add-cell').onclick=()=>{
      if(m.historic||m.paper.pictures)return
      const answer=prompt('현재 시트의 셀 주소를 적어 주세요. 빈칸은 B12 숫자 또는 B12 날짜처럼 입력 형식을 지정할 수 있습니다.')?.trim().toUpperCase()
      const [addr,format]=(answer||'').split(/\s+/)
      if(!addr)return
      const legacy=/\.xls$/i.test(this.input.file.name)
      if(!/^[A-Z]{1,3}[1-9]\d{0,6}$/.test(addr)||Number(addr.match(/\d+$/)[0])>(legacy?65536:1048576)||
        [...addr.replace(/\d+$/,'')].reduce((a,c)=>a*26+c.charCodeAt(0)-64,0)>(legacy?256:16384))return alert('셀 주소를 확인하세요.')
      const present=all.get(this.key({sheet:m.sheet,addr}))
      if(present?.locked||this.fixedDate({sheet:m.sheet,addr}))return alert('수식 또는 보호된 칸입니다.')
      const type=present?.type||({'숫자':'number','날짜':'date','문자':'text'})[format]
      if(!this.manual.some(x=>x.sheet===m.sheet&&x.addr===addr))this.manual=[...this.manual,{sheet:m.sheet,addr,type}]
      this.resetTable();this.section='manual'
      this.recalc()
    }
    if(m.historic||m.paper.pictures)$('fs-add-cell').disabled=true
    this.drawTable()
    this.view.mount()
  }
  resetTable(){this.section='';this.query='';this.page=0}
  async apply(){
    if(this.working)return
    if(this.needsRefresh&&!await this.recalc())return
    if(!this.pending.length)return
    const list=this.pending.filter(c=>this.edits.get(this.key(c))?.source!=='직접 입력')
    if(!list.length)return alert('직접 수정한 칸은 개별 제안에서 반영하세요.')
    const replacing=list.filter(c=>String(c.value??'').trim()!=='').length
    if(!confirm(`${list.length}칸에 제안을 반영할까요? 현재 값이 있는 ${replacing}칸이 바뀝니다. 직접 입력한 칸은 유지합니다.`))return
    this.recalc(()=>{
      for(const c of list)this.set(c,c.suggest,'자동 작성')
      this.resetTable();this.section='changes'
    })
  }
  async save(){
    if(this.working)return
    if(this.needsRefresh&&!await this.recalc())return
    this.working=true
    this.root.querySelector('.fs-work').inert=true
    try{
      await SheetStore.commit([[this.draftId,{...this.recovery,original:this.input.file,draft:true,cleanMonth:!!this.cleanMonth,changes:[...this.edits],sheet:this.sheet,manual:this.manual}]])
      this.dirty=false
      $('fs-progress').textContent='이 기기에 임시 저장됨 · '+this.edits.size+'칸'
    }catch{alert('저장 공간을 확인하세요. 닫기 전에 엑셀 사본을 내려받아 주세요.')}
    finally{this.working=false;this.root.querySelector('.fs-work').inert=false}
  }
  async export(){
    if(this.working)return
    if(this.needsRefresh&&!await this.recalc())return
    const {file,day}=this.input,m=this.model
    const unchanged=!this.edits.size&&!m.copyTo
    if(!confirm(`변경 ${this.edits.size}칸 · 미반영 제안 ${this.pending.length}칸 · 확인할 항목 ${m.issues.length}건\n${unchanged?'변경이 없습니다. 원본을 그대로 내려받을까요?':'현재 입력값으로 전체 통합문서 사본을 만들까요?'} 다른 시트와 메모, 도형도 포함됩니다. Excel에서 수식을 다시 계산한 뒤 검토하세요.`))return
    this.working=true
    try{
      $('fs-progress').textContent='기존 양식으로 사본 생성 중…'
      this.root.querySelector('.fs-work').inert=true
      const changes=this.changes()
      const blob=unchanged?file:await FormExport.create(file,changes)
      const a=document.createElement('a')
      a.href=URL.createObjectURL(blob)
      a.download=file.name.replace(/(\.xls[xm]?)$/i,'_'+day+(unchanged?'_원본$1':'_작성본$1'))
      a.click();setTimeout(()=>URL.revokeObjectURL(a.href),60000)
      if(!this.auto)this.dirty=false
      $('fs-progress').textContent='사본 생성 완료 · '+changes.edits.length+'칸'
    }catch(err){
      $('fs-progress').textContent='사본을 만들지 못했습니다.'
      alert(err.message)
    }finally{this.working=false;this.root.querySelector('.fs-work').inert=false}
  }
  sectionsFor(){
    const available=[]
    if(this.pending.length)available.push({id:'suggest',title:'자동 입력 제안',columns:['위치','현재 값','입력 제안','근거','반영'],rows:this.pending.map(c=>[
      c.sheet+'!'+c.addr,this.display(c.value)||'빈칸',this.display(c.suggest)||'비우기',c.reason||'자료 대조',{apply:c}
    ])})
    if(this.edits.size)available.push({id:'changes',title:'변경 내역',columns:['위치','원본','바뀐 값','입력 방식','복원'],rows:[...this.edits.values()].map(e=>[e.sheet+'!'+e.addr,this.display(e.original)||'빈칸',this.display(e.value)||'빈칸',e.source,{undo:e}])})
    this.model.sections.forEach((s,i)=>available.push({...s,id:s.title==='직접 추가한 입력 칸'?'manual':'s'+i}))
    return available
  }
  drawTable(){
    const pane=$('fs-section'),sections=this.sectionsFor()
    if(!sections.length){pane.innerHTML='<p>자동 인식되는 표가 없습니다. 양식이나 시트를 확인하세요.</p>';return}
    const section=sections.find(t=>t.id===this.section)||sections[0]
    this.section=section.id
    pane.innerHTML=`<div class="fs-nav"><select aria-label="작성 항목" id="fs-pick">${sections.map(s=>`<option value="${s.id}" ${s===section?'selected':''}>${esc(s.title)} · ${s.rows.length}행</option>`).join('')}</select>
      <input id="fs-query" aria-label="표 안에서 찾기" type="search" value="${esc(this.query)}" placeholder="행·셀·항목 찾기"></div>
      <div class="fs-tabs">${sections.map(s=>`<button class="${s===section?'on':''}" data-table="${s.id}">${esc(s.title)} <b>${s.rows.length}</b></button>`).join('')}</div>
      ${section.description?`<p>${esc(section.description)}</p>`:''}
      <div id="fs-rows"></div>`
    const switchTo=id=>{this.section=id;this.query='';this.page=0;this.drawTable()}
    $('fs-pick').onchange=e=>switchTo(e.target.value)
    pane.querySelectorAll('[data-table]').forEach(b=>b.onclick=()=>switchTo(b.dataset.table))
    $('fs-query').oninput=e=>{this.page=0;this.query=e.target.value;this.drawRows(section)}
    this.drawRows(section)
  }
  drawRows(section){
    const query=this.query.toLocaleLowerCase().trim()
    const rows=section.rows.filter(r=>!query||r.some(x=>String(x?.addr?x.addr+' '+x.value:x??'').toLocaleLowerCase().includes(query)))
    const pages=Math.max(1,Math.ceil(rows.length/25))
    this.page=Math.min(this.page,pages-1)
    const cells=[]
    const display=v=>{
      if(!v||typeof v!=='object')return esc(this.display(v))
      const index=cells.push(v)-1
      if(v.apply)return `<button data-apply="${index}" class="xl-outline">반영</button>`
      if(v.undo)return this.fixedDate(v.undo)?'작성일 기준':`<button data-undo="${index}" class="xl-outline">되돌리기</button>`
      if(this.fixedDate(v))return `<button type="button" data-guide="${index}" class="fs-lock">${esc(v.value)}<small>작성일 기준 · 설명</small></button>`
      if(v.locked)return `<button type="button" data-guide="${index}" class="fs-lock">${esc(this.display(v.value))}<small>${esc(v.addr)} · ${v.formula?'수식':'잠김'} 설명</small></button>`
      const proposed=v.suggest!==undefined&&String(v.value)!==String(v.suggest)
      const date=v.type==='date',num=v.type==='number'
      const cls=this.edits.has(this.key(v))?'fs-edited':proposed?'fs-proposed':''
      const val=String(v.value??'')
      return `<div class="fs-cell ${cls}"><label><small>${esc(v.addr)}${proposed?' · 제안 있음':''}</small>
        ${!date&&!num&&(val.length>35||val.includes('\n'))?`<textarea rows="2" data-cell="${index}" aria-label="${esc(v.addr)}">${esc(val)}</textarea>`:
          `<input data-cell="${index}" type="${date?'date':'text'}" ${num?'inputmode="decimal"':''} aria-label="${esc(v.addr)}" value="${esc(val)}">`}
        </label>${proposed?`<button class="accent" data-offer="${index}" title="${esc(v.reason)}">↳ ${esc(this.display(v.suggest))||'비우기'}</button>`:''}</div>`
    }
    const root=$('fs-rows')
    root.innerHTML=`<div class="fs-table-wrap"><table class="fs-table"><thead><tr>${section.columns.map(c=>`<th>${esc(c)}</th>`).join('')}</tr></thead>
      <tbody>${rows.slice(this.page*25,this.page*25+25).map(row=>`<tr>${row.map((c,i)=>`<td data-label="${esc(section.columns[i])}">${display(c)}</td>`).join('')}</tr>`).join('')}</tbody></table></div>
      ${rows.length?'':'<p>조건에 맞는 행이 없습니다.</p>'}
      <div class="bar fs-page"><small class="grow">${rows.length}행 · ${this.page+1} / ${pages}쪽</small>
        <button class="xl-outline" id="fs-prev" ${this.page?'':'disabled'}>이전</button>
        <button class="xl-outline" id="fs-next" ${this.page+1<pages?'':'disabled'}>다음</button></div>`
    $('fs-next').onclick=()=>{this.page++;this.drawRows(section)}
    $('fs-prev').onclick=()=>{this.page--;this.drawRows(section)}
    root.querySelectorAll('[data-guide]').forEach(el=>el.onclick=()=>{
      const c=cells[+el.dataset.guide]
      if(this.view.p.sheet!==c.sheet)return this.view.tab(c.sheet)
      this.view.mode(false)
      this.view.go(c.addr)
      SheetGuide.show(this.view,c.addr)
    })
    root.querySelectorAll('[data-cell]').forEach(el=>{
      const c=cells[el.dataset.cell]
      if(this.auto)el.oninput=e=>{
        if(e.isComposing||el.validity.badInput)return
        try{
          this.set(c,el.value,'직접 입력')
          c.value=el.value
          el.dataset.captured=el.value
          this.needsRefresh=true
          el.closest('.fs-cell').classList.add('fs-edited')
          this.auto.changed()
          this.status()
        }catch{
          clearTimeout(this.auto.timer)
          this.auto.status('입력 형식을 확인하세요.')
        }
      }
      el.onchange=()=>{
        try{
          if(!this.auto||el.dataset.captured!==el.value){
            this.set(c,el.value,'직접 입력')
            this.auto?.changed()
          }
          c.value=el.value
          this.needsRefresh=true
          el.closest('.fs-cell').classList.add('fs-edited')
          this.status()
          if(this.auto){
            clearTimeout(this.timer)
            this.timer=setTimeout(()=>{
              if(!this.working&&this.root.open&&!this.root.querySelector('input:focus,textarea:focus,select:focus'))this.recalc()
            },650)
            return
          }
          $('fs-progress').textContent+=' · 다시 검산 가능'
          // Let tabbing and action buttons finish first. Do not replace an active input.
          clearTimeout(this.timer)
          this.timer=setTimeout(()=>{
            if(!this.working&&this.root.open&&!this.root.querySelector('input:focus,textarea:focus,select:focus'))this.recalc()
          },650)
        }catch(e){alert(e.message);el.value=c.value}
      }
    })
    root.querySelectorAll('[data-apply],[data-offer]').forEach(el=>el.onclick=async()=>{
      const c=el.hasAttribute('data-apply')?cells[el.dataset.apply].apply:cells[el.dataset.offer]
      if(this.needsRefresh){
        if(!await this.recalc())return
        const current=this.cells.get(this.key(c))
        if(current?.suggest!==c.suggest||current?.locked)return alert('재검산으로 제안이 변경되었습니다. 다시 확인하세요.')
      }
      this.recalc(()=>this.set(c,c.suggest,'제안 반영'))
    })
    root.querySelectorAll('[data-undo]').forEach(el=>el.onclick=()=>{
      const item=cells[el.dataset.undo].undo
      this.recalc(()=>{
        const c=this.cells.get(this.key(item))
        if(c&&this.model.copyTo&&this.model.clearOnCopy?.includes(item.addr))
          this.set(c,c.copyDefault??'',c.copyDefault?'항목 유지':'이전 자료 비움')
        else this.edits.delete(this.key(item))
        this.dirty=true
      })
    })
  }
}
