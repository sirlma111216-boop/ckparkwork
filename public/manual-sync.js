// File IDs, workbook addresses, baseline and conflict details never leave this device.
// Only already-matched progress keys are passed to the regular cloud save path.
const ManualSync=(()=>{
  const prefKey='manual:selection'
  let bridge,choice='',loading=true,working=false,wake,revision=0,lastList=''
  let state={},cache=null
  const historyKey=id=>'manual:checks:'+id
  const candidates=()=>[...ExcelLinks.rows.values()].filter(r=>r.k==='manual'&&/\.xls[xm]?$/i.test(r.name)&&!r.missing&&r.handle)
    .sort((a,b)=>a.path.localeCompare(b.path,'ko'))
  function selection(list=candidates()){
    if(choice==='off')return null
    if(choice)return list.find(r=>r.id===choice)
    return list.length===1?list[0]:null
  }
  function panel(){
    return '<div id="manual-sync">'+content()+'</div>'
  }
  function hint(){
    const has=state.error||state.conflicts?.length||state.pending
    const msg=state.error||`${state.conflicts?.length||0}건 확인 필요`
    return `<div id="manual-hint">${has?`<button onclick="ManualSync.visit()">인수인계 엑셀 · ${esc(state.pending?'저장 대기':msg)} ›</button>`:''}</div>`
  }
  function visit(){
    page(6)
    $('manual-sync')?.scrollIntoView({block:'center'})
  }
  function content(){
    if(loading)return ''
    const list=candidates(),row=selection(list),off=choice==='off'
    if(!list.length&&!choice)return ''
    const data=state.id===row?.id?state:{}
    const problems=data.conflicts||[]
    const text=off?'일시 중지':!row?(choice?'선택한 파일의 위치·권한을 확인하세요.':'연결할 인수인계 파일을 선택하세요.'):
      data.error||row.error||(data.pending?'변경 사항 확인 중…':problems.length?'양쪽에서 바뀐 업무 '+problems.length+'건':
      data.summary||'연결 확인 중…')
    const choices=[['',list.length===1?'자동 · '+list[0].path:'자동 선택 · 후보 '+list.length+'개'],
      ...list.map(r=>[r.id,r.path]),['off','자동 동기화 끄기']]
    if(choice&&!choices.some(([id])=>choice===id))choices.push([choice,'기존 연결 파일을 찾을 수 없습니다.'])
    return `<section class="xl-box mc-box">
      <div class="bar"><div class="grow"><h3>인수인계 · 완료 체크</h3>
       <div class="${data.error||problems.length||!row&&!off?'xl-warn':'accent'}" id="mc-status" role="status">${esc(text)}</div></div>
       ${row?`<button class="xl-outline" id="mc-now" onclick="ManualSync.now()" ${working?'disabled':''}>지금 동기화</button>`:''}</div>
      <label class="mc-file">연결 파일<select id="mc-file" onchange="ManualSync.choose(this.value)" ${working?'disabled':''}>${choices.map(([id,label])=>
        `<option value="${esc(id)}" ${choice===id?'selected':''}>${esc(label)}</option>`).join('')}</select></label>
      ${data.recent?`<small class="mc-last">${esc(data.recent)}</small>`:''}
      ${problems.map((c,i)=>`<div class="mc-conflict">
        <b>${esc(c.date)} · ${esc(c.title)}</b>
        <small>${esc(c.sheet)} ${esc(c.addr)} · 엑셀 ${c.checked?'완료':'미완료'} / 앱 ${c.done}개 완료, 전체 ${c.total}개 · ${c.p}/${c.max}단계</small>
        <div class="bar"><button class="xl-outline" onclick="ManualSync.decide(${i},'app')">앱 기준으로 맞추기</button>
        <button class="xl-outline" onclick="ManualSync.decide(${i},'excel')">엑셀 기준으로 맞추기</button></div></div>`).join('')}
      <details id="mc-details"><summary>동기화 기준과 확인 사항${data.skipped?' · 제외 '+data.skipped+'건':''}</summary>
      <p>업무명·기준일·처리일이 일치하는 업무와 연간 업무의 체크만 연결합니다. 처음에는 양쪽의 완료 표시를 합치고, 이후에는 체크와 해제를 모두 반영합니다.</p>
      <p>한 줄에 연결된 업무가 여러 개면 모두 마쳐야 엑셀에 체크됩니다. 엑셀에서 체크하면 해당 업무 모두가 앱에서 완료됩니다. 별도 지급 준비표는 바뀌지 않습니다.</p>
      <p>엑셀은 저장 후 닫아 주세요. 앱을 다시 열거나 이 탭에 돌아오면 자동으로 확인합니다. 원본과 백업은 이 기기에만 남습니다. 공개 앱에서 다른 사람이 바꾼 완료 상태도 연결 파일에 반영될 수 있습니다.</p>
      ${(data.issues||[]).slice(0,8).map(v=>`<small>${esc(v)}</small>`).join('')}
      </details></section>`
  }
  function paint(){
    if($('manual-sync')&&document.activeElement!==$('mc-file')){
      const wasOpen=$('mc-details')?.open
      $('manual-sync').innerHTML=content()
      if(wasOpen&&$('mc-details'))$('mc-details').open=true
    }
    if($('manual-hint'))$('manual-hint').outerHTML=hint()
  }
  async function choose(value){
    $('mc-file')?.blur()
    if(working||value===choice)return
    if(value&&value!=='off'&&!candidates().some(r=>r.id===value))return
    try{
      await navigator.locks.request('ckpark-manual-checks',()=>SheetStore.commit([[prefKey,{flow:true,choice:value}]]))
      select(value)
    }catch{alert('연결 설정을 저장하지 못했습니다. 브라우저 저장 공간을 확인하세요.')}
  }
  function select(value){
    choice=value
    revision++
    cache=null
    state={}
    paint()
    notify()
  }
  function discover(){
    if(loading)return
    const signature=JSON.stringify(candidates().map(r=>[r.id,r.error,r.checked]))
    if(lastList===signature)return
    lastList=signature
    paint()
    notify()
  }
  function notify(){
    if(loading)return
    clearTimeout(wake)
    wake=setTimeout(()=>sync(false),300)
  }
  async function start(service){
    bridge=service
    try{choice=(await SheetStore.get(prefKey))?.choice||''}
    catch{choice='off'}
    loading=false
    discover()
    setInterval(()=>sync(false),7000)
    window.addEventListener('focus',notify)
    window.addEventListener('online',notify)
    document.addEventListener('visibilitychange',notify)
  }
  function scheduleFor(rows){
    const months=[...new Set(rows.map(r=>r.date.slice(0,7)))].sort()
    const tasks=new Map(),years=[]
    let until=''
    for(const ym of months){
      const m=ym+'-01'
      if(m>=until){
        // schedule() covers five months. Leave a month of overlap for
        // end-of-month deadlines that move to the previous working day.
        for(const t of schedule(m)){
          // A regular approval can also have linked supporting documents.
          // Other months include bare overrides for out-of-window tasks.
          // Keep the scheduled occurrence with the original site family ID.
          if(!t.checkKey&&t.type!=='엑셀'&&(!tasks.has(t.key)||t.id))tasks.set(t.key,t)
        }
        until=month(m,2)
      }
      const parts=(db.annual[m]??(db.templates?.[+m.slice(5,7)-1]||'').split(/ · | \/ /).filter(Boolean))
        .map((title,i)=>({title,key:m+i,p:db.progress[m+i]||0}))
      years.push({raw:m,parts})
    }
    return {tasks:[...tasks.values()],annual:years}
  }
  function allowedUpdates(updates,input){
    const limit=new Map(input.tasks.map(t=>[t.key,t.steps.length]))
    const years=new Set(input.annual.flatMap(y=>y.parts.map(t=>t.key)))
    const seen=new Set()
    return updates.map(({key,p})=>{
      const annual=years.has(key)
      if(seen.has(key)||!Number.isInteger(p)||p<0||p>(annual?1:limit.get(key)??-1))throw Error('완료 항목을 확인하세요.')
      seen.add(key)
      return {key,p,annual}
    })
  }
  let decisionId=0
  async function decide(index,side){
    const conflict=state.conflicts?.[index]
    if(!conflict||!['app','excel'].includes(side))return
    const {id,version,hash}=state,rev=revision,token=++decisionId
    // A periodic read or workbook scan may still be finishing when the
    // button is pressed. Never apply a choice to another conflict or file.
    const current=()=>token===decisionId&&rev===revision&&selection()?.id===id&&
      state.version===version&&state.hash===hash&&state.conflicts?.some(c=>c.id===conflict.id)
    for(let n=0;n<40&&current();n++){
      if(!working&&!loading&&bridge.ready()){
        await sync(true,{id:conflict.id,side,version,hash})
        if(!current())return
      }
      await new Promise(resolve=>setTimeout(resolve,125))
    }
    if(current()){
      state.error='동기화가 진행 중입니다. 완료 후 기준을 다시 선택하세요.'
      paint()
    }
  }
  async function sync(force=false,decision){
    if(working||loading||!bridge.ready())return
    if(!candidates().length&&!choice)return
    // Another tab can pause or switch the active workbook.
    const pref=await SheetStore.get(prefKey).catch(()=>({choice:'off'}))
    if(working)return
    if((pref?.choice||'')!==choice){select(pref?.choice||'');return}
    const row=selection()
    if(!row||row.error||!row.checked){
      if(state.id!==row?.id||row?.error){state={id:row?.id};paint()}
      return
    }
    working=true
    const rev=revision
    let changed=false
    try{
      await navigator.locks.request('ckpark-manual-checks',async()=>{
        if(((await SheetStore.get(prefKey))?.choice||'')!==choice){notify();return}
        const version=bridge.ready()
        if(!version||rev!==revision||selection()?.id!==row.id)return
        const {handle,id}=row
        const current=await handle.getFile()
        if(!force&&!state.pending&&cache?.id===id&&cache.version===version&&current.size===cache.size&&
           current.lastModified===cache.at&&Date.now()-cache.time<60000)return
        changed=true
        if(force||state.id!==id){state={id,pending:true};paint()}
        const key=historyKey(id)
        const history=await SheetStore.get(key)
        const snapshot=await ExcelLinks.read(id)
        const file=snapshot.file,hash=snapshot.hash
        if(!file||!snapshot.linked||snapshot.k!=='manual')throw Error('인수인계 자료의 분류와 연결을 확인하세요.')
        const input=cache?.id===id&&cache.hash===hash&&cache.input?cache.input:await SheetStore.run({action:'manual',file})
        const live=()=>rev===revision&&selection()?.id===id&&row.hash===hash
        if(!live()||bridge.ready()!==version){notify();return}
        if(!input.rows?.length)throw Error('인수인계 달력의 날짜, 업무명과 □ 또는 ☑ 칸을 찾지 못했습니다.')
        const context=scheduleFor(input.rows)
        let resolve
        if(decision){
          if(decision.version!==version||decision.hash!==hash)throw Error('표시한 뒤 앱이나 파일이 바뀌었습니다. 다시 확인해 주세요.')
          resolve={[decision.id]:decision.side}
        }
        const plan=ManualPlan.plan({rows:input.rows,...context,baseline:history?.baseline,resolve})
        const {next,writes,conflicts,matched,partial,skipped}=plan
        if(!matched)throw Error('일치하는 업무가 없습니다. 엑셀과 앱의 업무명·기준일·처리일을 확인하세요.')
        const updates=allowedUpdates(plan.updates,context)
        let blob
        // Construct and verify the new file in memory before changing either side.
        if(writes.length){
          blob=await FormExport.create(file,{edits:writes})
          await SheetStore.run({action:'manual',file,after:blob,edits:writes})
        }
        let saved=snapshot,confirmed=version
        const touched=writes.length+updates.length
        if(touched){
          if(!live()||bridge.ready()!==version){notify();return}
          if((await ExcelDisk.snapshot(handle)).hash!==hash)throw Error('확인 중 엑셀이 바뀌어 다시 읽습니다.')
          confirmed=await bridge.exchange(version,updates)
          if(!confirmed||!live()||confirmed!==bridge.ready()){notify();return}
          if(writes.length){
            // A simultaneous Excel import has already reached the cloud.
            // Keep its undo stages even if an unrelated export hits a lock.
            if(updates.length){
              const changedKeys=new Set(updates.map(t=>t.key))
              const baseline={...history?.baseline}
              for(const [k,item] of Object.entries(next)){
                if(item.cards.some(c=>changedKeys.has(c.key)))baseline[k]=item
              }
              await SheetStore.commit([[key,{flow:true,baseline,recent:history?.recent||''}]])
              if(!live()||confirmed!==bridge.ready()){notify();return}
            }
            saved=await ExcelLinks.write(id,hash,blob,row.lastDay,row.refs)
          }
        }
        const time=new Date().toLocaleString('ko-KR',{month:'numeric',day:'numeric',hour:'2-digit',minute:'2-digit'})
        const recent=touched?`${time} · 엑셀에 ${writes.length}칸 반영 · 앱에 ${updates.length}건 반영`:history?.recent||''
        // A failed or locked export never advances that row's baseline. The
        // next pass reads the latest disk version and recomputes the diff.
        if(touched||!history||JSON.stringify(history.baseline)!==JSON.stringify(next)){
          await SheetStore.commit([[key,{flow:true,baseline:next,recent}]])
        }
        state={id,conflicts,skipped,issues:input.issues,version:confirmed,hash:saved.hash,recent,
          summary:`자동 동기화 · ${matched.toLocaleString()}개 연결${partial?' · 일부 진행 '+partial+'건':''}${skipped?' · 미연결 '+skipped+'건':''}`}
        cache={id,hash:saved.hash,at:saved.file.lastModified,size:saved.file.size,version:confirmed,
          time:Date.now(),input:writes.length?null:input}
        if(bridge.ready()!==confirmed)notify()
      })
    }catch(e){
      changed=true
      cache=null
      const error=e.code==='locked'?'Excel에서 저장하고 닫으면 자동으로 다시 반영합니다.':
        ['NotAllowedError','SecurityError'].includes(e.name)?'업무 폴더 권한을 다시 허용해 주세요.':
        e.name==='Error'?e.message:'파일 위치와 인터넷 연결을 확인하세요. 자동으로 다시 시도합니다.'
      state={id:row.id,error}
    }finally{
      working=false
      if(changed)paint()
    }
  }
  return {start,notify,discover,panel,hint,visit,choose,decide,now:()=>sync(true)}
})()
