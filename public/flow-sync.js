// Only an explicit edit in a connected ledger (or a retry) can start a local sync.
// Calendar updates, initial indexing and viewing an editor never write to disk.
class FlowSync {
  constructor(grid){
    this.grid=grid
    const {linkId,day}=grid.input
    this.id=linkId
    this.day=day
    this.ym=day.slice(0,7)
    this.targets={report:'총무과 일일보고서',monthly:'월간 수입지출내역'}
    this.settingsKey='flow:targets:'+linkId+':'+this.ym
    this.statusKey='flow:status:'+linkId+':'+day
    this.prefs={}
    this.undo=new Map()
    this.touched=new Set()
  }
  async init(){
    try{
      this.prefs=(await SheetStore.get(this.settingsKey))?.prefs||{}
      const last=await SheetStore.get(this.statusKey)
      if(last?.hash===this.grid.input.diskHash){
        this.last=last
        this.care=last.care
        for(const addr of last.edited||[])this.touched.add(addr)
      }
    }catch{this.disabled='연결 기록을 읽을 수 없습니다. 브라우저 저장 공간을 확인하세요.'}
  }
  choose(k){
    const root=ExcelLinks.rows.get(this.id)?.rootName
    const list=[...ExcelLinks.rows.values()].filter(r=>r.handle&&!r.missing&&r.rootName===root&&r.id!==this.id&&r.g===2&&r.k===k&&
      (k==='monthly'&&r.flowMonths&&!r.fixed?r.flowMonths.includes(this.ym):r.ym===this.ym))
      .sort((a,b)=>a.path.localeCompare(b.path,'ko'))
    const choice=this.prefs[k]
    if(choice==='off')return {list,off:true,message:'연결 안 함'}
    const row=choice?list.find(x=>x.id===choice):list.length===1?list[0]:null
    const message=!list.length?'해당 월 파일 없음':choice&&!row?'연결 파일 확인':!row?`${list.length}개 중 선택 필요`:
      row.error?'파일 확인 필요':!row.checked?'분류 중':'자동 연결'
    return {list,row,message}
  }
  template(){
    const src=ExcelLinks.rows.get(this.id)
    const current=this.choose('monthly')
    if(!src?.rootName||current.list.length||current.off||this.prefs.monthly)return
    const prev=month(this.day,-1).slice(0,7)
    const templates=[...ExcelLinks.rows.values()].filter(r=>r.rootName===src.rootName&&r.dir&&!r.missing&&r.checked&&
      !r.error&&r.k==='monthly'&&r.g===2&&r.flowMonths?.includes(prev)&&/\.xlsx$/i.test(r.name))
    if(templates.length===1)return templates[0]
  }
  async makeMonth(){
    const src=this.template(),a=this.grid.auto
    if(!src||this.busy||a.running||this.creating)return
    if(!confirm(src.path+'\n연결 폴더에 '+this.ym+' 수입지출내역을 새로 만들까요? 연도별 폴더는 새 연도에 맞춰 만들고 이전 달 거래는 비웁니다.'))return
    this.creating=true
    this.message='월간 장부 준비 중…'
    this.paint()
    const task=ExcelLinks.newMonth(src,this.ym)
    a.running=task.catch(()=>{})
    try{
      await task
      this.message='월간 장부 연결 완료'
    }catch(e){this.message=e.name==='Error'?e.message:'새 파일을 만들 수 없습니다. 폴더 권한과 파일을 확인하세요.';alert(this.message);return}
    finally{this.creating=false;a.running=null;this.paint()}
    if(this.last&&this.touched.size)await this.retry()
  }
  options(){
    const disabled=this.busy||this.creating||this.grid.related?.busy?'disabled':''
    const monthButton=this.template()?'<button type="button" class="xl-outline" data-new-month '+disabled+'>'+this.ym+' 월간 장부 만들기</button>':''
    const care=this.last?.careNeeded?`<label>일일보고서 · ${this.day} 병원비 계좌수입
      <select data-care-rule ${disabled}>
        <option value="">간병비 처리 기준 확인 전 보류</option>
        <option value="medical" ${this.care==='medical'?'selected':''}>병원비만 반영 · 간병비 제외</option>
        <option value="combined" ${this.care==='combined'?'selected':''}>병원비와 계좌 간병비 합산</option>
      </select></label><small>이 날짜의 계좌수입에만 적용합니다. 월간 장부에서는 간병비를 분리합니다.</small>`:''
    return monthButton||care?'<div class="flow-options">'+monthButton+care+'</div>':''
  }
  bindOptions(el){
    const make=el.querySelector('[data-new-month]'),rule=el.querySelector('[data-care-rule]')
    if(make)make.onclick=()=>this.makeMonth()
    if(rule)rule.onchange=()=>{
      if(!rule.value||this.busy||this.grid.auto.running){rule.value=this.care||'';return}
      this.care=rule.value
      this.retry()
    }
  }
  paint(){
    this.grid.related?.paint()
    const el=this.grid.root?.querySelector('#flow-panel')
    if(!el)return
    const open=el.querySelector('details')?.open??this.open
    const last=this.last,errors=[...(last?.issues||[])],notes=[...(last?.notes||[])]
    const details=[],labels=[],missing=[]
    let count=0,needs=false
    for(const [k,title] of Object.entries(this.targets)){
      const {list,row,off,message}=this.choose(k),choice=this.prefs[k]||''
      const result=row&&last?.results?.[k]?.id===row.id?last.results[k]:null
      if(!off&&!row&&list.length)needs=true
      if(!off&&!row&&!list.length)missing.push(title)
      if(row)count++
      if(result){
        errors.push(...result.issues.map(t=>title+' · '+t))
        notes.push(...result.notes.map(t=>title+' · '+t))
      }
      labels.push(`<span class="${result?.issues.length||!off&&!row&&list.length?'late':''}">${title} <b>${esc(result?.message||message)}</b></span>`)
      const options=[['',list.length===1?'자동 · '+list[0].path:'자동 선택 · '+list.length+'개'],['off','연결 안 함'],...list.map(r=>[r.id,r.path])]
      if(choice&&!options.some(([v])=>v===choice))options.push([choice,'이전에 연결한 파일을 찾을 수 없습니다.'])
      details.push(`<label>${title}<select aria-label="${title}" data-flow="${k}" ${this.busy?'disabled':''}>${options.map(([v,t])=>
        `<option value="${esc(v)}" ${v===choice?'selected':''}>${esc(t)}</option>`).join('')}</select></label>`)
    }
    const note=this.disabled||this.message||(last?.pending?'이전 반영 미완료 · 다시 반영하세요.':errors.length?'확인 '+errors.length+'건':needs?'연결 파일 선택 필요':count?`자동 연결 ${count}개`:'연결 대상 없음')
    const warn=this.disabled||errors.length||needs||last?.pending
    el.innerHTML=`<div class="flow-head"><strong>연관 장부</strong><div id="flow-state" role="status">${labels.join('')}<b class="${warn?'late':'accent'}">${esc(note)}</b></div>
      <button type="button" class="xl-outline" id="flow-retry" ${this.busy||this.disabled?'disabled':''}>${last?'다시 반영':'지금 반영'}</button></div>
      ${this.options()}<details ${open?'open':''}><summary>연결 설정 · 반영 내역${errors.length?' · '+esc(errors[0].slice(0,75)):''}</summary>
        <div class="flow-selects">${details.join('')}</div>
        <small>병원 · ${this.ym}의 수입 명세와 지출 명세를 기준으로 저장합니다. 처음에 지금 반영을 누르면 기존 명세도 대조합니다. Excel에서 연결 파일을 닫아 두세요.</small>
        <small>해당 월 파일이 없으면 업무 폴더에 넣고 새로고침 후 다시 반영하세요. 연결을 바꾸면 이전 파일의 기록은 유지됩니다.</small>
        ${errors.map(t=>`<p class="late">${esc(t)}</p>`).join('')}
        ${[...new Set(notes)].map(t=>`<small>${esc(t)}</small>`).join('')}
      </details>`
    const foot=this.grid.root.querySelector('#flow-foot')
    if(foot){
      foot.textContent=(warn||this.busy?' · 연관 장부 '+note:'')+(missing.length?' · '+missing.join(', ')+' 해당 월 파일 없음':'')
      foot.classList.toggle('late',!!warn)
    }
    el.querySelector('details').ontoggle=e=>this.open=e.target.open
    el.querySelector('#flow-retry').onclick=()=>this.retry()
    this.bindOptions(el)
    for(const select of el.querySelectorAll('select[data-flow]'))select.onchange=()=>{
      if(this.busy||this.disabled)return
      const prefs={...this.prefs,[select.dataset.flow]:select.value}
      this.prefs=prefs
      this.message='다음 저장 때 적용 · 지금 반영 가능'
      this.paint()
      SheetStore.commit([[this.settingsKey,{flow:true,prefs}]]).catch(()=>{
        this.disabled='연결 설정을 저장하지 못했습니다.'
        this.paint()
      })
    }
  }
  async retry(){
    const g=this.grid,a=g.auto
    if(!this.busy&&a.running)await a.running
    if(this.busy||a.running||g.working||a.disposed)return
    if(a.pending)return a.flush(true)
    if(g.model.copyTo&&!a.written){this.message='경리일보에 먼저 입력하세요.';this.paint();return}
    const task=(async()=>{
      this.busy=true
      this.message='연결 파일 확인 중…'
      this.paint()
      try{
        const next=await ExcelLinks.read(this.id)
        if(next.hash!==a.expected)throw Error('경리일보가 바뀌었습니다. 다시 열어 주세요.')
        await this.sync(next,g.model.copyTo||g.model.sheet,[],!this.touched.size)
      }catch(e){this.message=e.message}
      finally{this.busy=false;this.paint()}
      return true
    })()
    a.running=task
    try{await task}finally{if(a.running===task)a.running=null}
  }
  ask(job){
    return new Promise((resolve,reject)=>{
      const worker=this.worker
      const fail=()=>{clearTimeout(timer);reject(Error('연동 도구를 열 수 없습니다. 새로고침 후 다시 반영하세요.'))}
      const timer=setTimeout(()=>{worker.terminate();fail()},90000)
      worker.onerror=fail
      worker.onmessage=({data})=>{
        clearTimeout(timer)
        if(data.error)reject(Error(data.error));else resolve(data.result)
      }
      worker.postMessage({...job,day:this.day,care:this.care})
    })
  }
  async sync(next,sheet,edited,full=false){
    if(this.disabled)return
    this.busy=true
    this.message='연관 장부 반영 중…'
    for(const a of edited)this.touched.add(a)
    const state={flow:true,hash:next.hash,edited:[...this.touched],issues:[],notes:[],results:{},pending:true,care:this.care}
    this.last=state
    try{
      this.paint()
      await SheetStore.commit([[this.statusKey,state]])
      const source=ExcelLinks.rows.get(this.id)
      if(source?.g!==2||source.k!=='ledger'||source.hash!==next.hash||this.grid.input.siteConflict)
        throw Error('병원 경리일보와 참고 자료의 사업장이나 파일 변경 여부를 확인하세요.')
      this.worker=new Worker('flow-worker.js')
      const info=await this.ask({file:next.file,kind:'ledger',sheet,edited:state.edited,full})
      state.issues=info.issues
      state.notes=info.notes
      state.careNeeded=info.careNeeded
      if(info.valid)for(const k of Object.keys(this.targets)){
        const {row,off,message}=this.choose(k)
        if(off)continue
        if(!row){
          if(this.prefs[k])state.issues.push(this.targets[k]+' · '+message)
          continue
        }
        try{
          const result=await navigator.locks.request('ckpark-flow-'+row.id,()=>this.apply(k,row,next))
          state.results[k]={id:row.id,...result}
        }catch(e){
          state.results[k]={id:row.id,message:'반영 보류',issues:[e.name==='Error'?e.message:'파일 접근 권한과 저장 공간을 확인하세요.'],notes:[]}
        }
      }
      state.pending=false
      await SheetStore.commit([[this.statusKey,state]])
    }catch(e){
      state.issues.push(e.name==='Error'?e.message:'연결 기록을 저장하지 못했습니다. 저장 공간을 확인하세요.')
    }finally{
      this.worker?.terminate()
      this.worker=null
      this.busy=false
      this.message=''
      this.paint()
    }
  }
  async apply(kind,row,source){
    const id=row.id,day=this.day,key='flow:history:'+id+':'+day
    const dest=await ExcelLinks.read(id)
    const check=async()=>{
      const src=ExcelLinks.rows.get(this.id)
      if(!src?.handle||src.hash!==source.hash||await dest.handle.isSameEntry(src.handle)||
         this.choose(kind).row?.id!==id||!dest.checked)throw Error('연결 대상이 바뀌었습니다. 분류와 작성일을 확인하세요.')
      if((await ExcelDisk.snapshot(src.handle)).hash!==source.hash)throw Error('경리일보가 다른 곳에서 변경되었습니다. 다시 열어 주세요.')
    }
    await check()
    let previous=await SheetStore.get(key)
    // Only an exact match can recover ownership if the browser was closed
    // between the disk write and the local history commit.
    if(previous?.pending){
      if(previous.pending.hash===dest.hash)previous=previous.pending
      else if(previous.before?.hash===dest.hash)previous=previous.before
      else throw Error('직전 저장 도중 파일이 변경됐습니다. 장부와 백업을 확인하세요.')
      await SheetStore.commit([[key,previous]])
    }
    if(previous?.sourceId&&previous.sourceId!==this.id&&Object.keys(previous.records).length)
      throw Error('이 날짜는 다른 경리일보와 이미 연결돼 있습니다.')
    const plan=await this.ask({kind,file:dest.file,previous})
    if(kind==='report'&&plan.separateCare&&this.last){
      this.last.careNeeded=false
      this.last.issues=this.last.issues.filter(s=>!s.startsWith('계좌 정산과 간병비가 함께'))
    }
    const {issues,notes}=plan
    if(!plan.valid)return {message:'반영 보류',issues,notes}
    if(!plan.edits.length)return {message:issues.length?'확인 필요':plan.matched?'일치 확인':'변경 없음',issues,notes}
    const blob=await FormExport.create(dest.file,plan)
    const hash=Array.from(new Uint8Array(await crypto.subtle.digest('SHA-256',await blob.arrayBuffer())),x=>x.toString(16).padStart(2,'0')).join('')
    const pending={flow:true,sourceId:this.id,records:plan.records,hash}
    const before={flow:true,records:{},...previous,hash:dest.hash}
    await check()
    await SheetStore.commit([[key,{flow:true,before,pending}]])
    let saved
    try{
      saved=await ExcelLinks.write(id,dest.hash,blob,day,dest.refs)
    }catch(e){
      const current=await ExcelDisk.snapshot(dest.handle).catch(()=>null)
      if(current?.hash===before.hash)await SheetStore.commit([[key,before]])
      throw e
    }
    if(saved.hash!==hash)throw Error('저장된 장부를 확인하세요.')
    const snapshot=this.undo.get(id)
    if(!snapshot)this.undo.set(id,{file:dest.file,key,before,expected:hash})
    else if(snapshot.expected===dest.hash)snapshot.expected=hash
    await SheetStore.commit([[key,pending]])
    if(!this.prefs[kind]){
      this.prefs[kind]=id
      await SheetStore.commit([[this.settingsKey,{flow:true,prefs:this.prefs}]])
    }
    return {message:`${plan.edits.length}칸 반영`,issues,notes,count:plan.edits.length,
      lines:[...new Set(plan.edits.slice(0,12).map(e=>(plan.copyTo||e.sheet||plan.sheet)+'!'+e.addr))]}
  }
  async restore(){
    const failed=[]
    for(const [id,entry] of this.undo){
      try{
        await navigator.locks.request('ckpark-flow-'+id,async()=>{
          const r=ExcelLinks.rows.get(id)
          await ExcelLinks.write(id,entry.expected,entry.file,this.day,r.refs)
          await SheetStore.commit([[entry.key,entry.before]])
        })
      }catch{failed.push(ExcelLinks.rows.get(id)?.name||'연결 파일')}
    }
    await SheetStore.commit([],[this.statusKey])
    if(failed.length)alert('다음 장부는 되돌리지 못했습니다. 파일 잠금과 변경 사항을 확인하세요.\n'+failed.join('\n'))
  }
}
