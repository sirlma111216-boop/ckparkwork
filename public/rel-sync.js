// One queue per connected editor. Indexing, opening and previewing a file
// do not enqueue anything. Only changed source cells start a propagation.
class RelatedBooks {
  constructor(grid){
    this.grid=grid
    this.id=grid.input.linkId
    this.day=grid.input.day
    this.key='flow:related:'+this.id
    this.undo=new Map()
    this.prefs={}
    this.fields=[]
    this.latest=grid.input.file
  }
  async init(){
    const last=await SheetStore.get(this.key).catch(()=>null)
    this.prefs=last?.prefs||{}
    if(last?.hash===this.grid.input.diskHash)this.before=this.last=last
    if(typeof DayRelations!=='undefined')this.dayBefore=await DayRelations.snapshot(this.day,this.id)
  }
  docs(){
    return [...ExcelLinks.rows.values()].filter(r=>r.handle&&!r.missing).map(r=>{
      const {id,k,g,ym,name,path,rootName,fixed,flowMonths,relations,hash}=r
      return {id,k,g,ym,name,path,rootName,fixed,flowMonths,relations,hash,legacy:/\.xls$/i.test(name)}
    })
  }
  paint(){
    const button=$('rel-open')
    if(!button)return
    const results=[...(this.last?.results||[])]
    const flow=this.grid.flow
    if(flow){
      for(const k of Object.keys(flow.targets)){
        const {row,off,message}=flow.choose(k)
        const r=flow.last?.results?.[k]
        if(r&&r.id===row?.id)results.unshift({...r,k,matched:r.message==='일치 확인'})
        else if(!row&&!off)results.unshift({k,issues:[flow.targets[k]+' · '+message]})
        else results.unshift({k,id:row?.id,message:off?'연결 안 함':flow.busy?'대조 중':flow.last?'반영 결과 미확인':'연결됨 · 입력 대기'})
      }
      if(flow.last?.issues?.length)results.push({id:this.id,issues:flow.last.issues})
    }
    const held=results.filter(r=>r.issues?.length).length
    const written=results.filter(r=>r.count).length
    const matched=results.filter(r=>r.matched&&!r.count).length
    const pending=this.last?.pending||flow?.last?.pending
    const detail=held?'확인 '+held+'건':pending?'반영 미완료':written?written+'개 반영':matched?matched+'개 일치':this.last?'추가 변경 없음':'자동 반영'
    button.textContent='연관 문서 · '+(this.busy||flow?.busy?'확인 중…':detail)
    button.classList.toggle('late',!!held||!!pending&&!this.busy)
    const modal=$('rel-detail')
    if(!modal?.open)return
    const file=id=>ExcelLinks.rows.get(id)?.path||ExcelLinks.rows.get(id)?.name||'연결 파일'
    const content=results.map((r,i)=>{
      const status=r.message||(r.count?r.count+'칸 반영':r.matched?'일치 확인':'반영 보류')
      const select=r.slot?`<select aria-label="연결 파일 선택" data-slot="${esc(r.slot)}"><option value="">연결할 파일 선택</option>${r.candidates.map(id=>`<option value="${esc(id)}">${esc(file(id))}</option>`).join('')}</select>`:''
      const dest=ExcelLinks.rows.get(r.id)
      const jump=dest?.handle&&!dest.error&&!dest.missing&&dest.id!==this.id?
        `<button type="button" class="xl-outline" data-open-book="${i}" ${this.busy||flow?.busy||flow?.creating?'disabled':''}>${r.k==='report'?'보고서':r.k==='monthly'?'월간 내역':'연결 파일'} 열기</button>`:''
      return `<article><strong>${esc(r.id?file(r.id):SheetPlan.kinds[r.k]||'연관 문서')}</strong><b>${esc(status)}</b>
        ${r.from?`<small>${esc(file(r.from))}에서 연결</small>`:''}
        ${r.lines?.length?`<p>${esc(r.lines.join(' · '))}</p>`:''}
        ${(r.issues||[]).map(s=>`<p class="late">${esc(s)}</p>`).join('')}${select}${jump}</article>`
    }).join('')
    modal.innerHTML=`<div class="bar"><h3 class="grow">연관 문서 자동 반영</h3><button type="button" id="rel-close">닫기 ×</button></div>
      <p>연결한 폴더에 저장할 때 함께 반영합니다. 업무와 기간, 항목이 일치하는 문서만 수정합니다.</p>
      ${flow?.options()||''}
      ${flow?`<p>문서를 열면 현재 장부를 닫고 이동합니다. 보고서는 확인 후 직접 전송하세요.</p>
        <button type="button" class="xl-outline" id="rel-settings">연결 파일 설정</button>
        ${flow.last?'<button type="button" class="xl-outline" id="rel-reapply">경리일보 다시 반영</button>':''}`:''}
      ${content||`<p>${this.busy?'연관 자료를 대조하고 있습니다.':this.last?'이번 입력으로 변경할 다른 문서를 찾지 못했습니다.':'첫 입력을 저장하면 여기에 결과가 표시됩니다.'}</p>`}
      ${this.last?.jobs?.length?'<button type="button" class="primary" id="rel-retry">보류 건 다시 확인</button>':''}`
    $('rel-close').onclick=()=>modal.close()
    if(flow){
      $('rel-settings').onclick=()=>{
        modal.close()
        this.grid.view.mode(true)
        const panel=this.grid.root.querySelector('#flow-panel')
        const details=panel.querySelector('details')
        details.open=true
        panel.scrollIntoView({block:'center'})
      }
      if($('rel-reapply'))$('rel-reapply').onclick=()=>flow.retry()
    }
    modal.querySelectorAll('[data-open-book]').forEach(el=>el.onclick=async()=>{
      if(this.busy||flow?.busy||flow?.creating)return
      const id=results[+el.dataset.openBook].id
      modal.close()
      await FormStudio.close()
      if(!$('writer').open)await ExcelLinks.launch(id,true,false,this.day)
    })
    flow?.bindOptions(modal)
    modal.querySelectorAll('[data-slot]').forEach(el=>el.onchange=()=>{
      if(el.value){this.prefs[el.dataset.slot]=el.value;this.retry()}
    })
    if($('rel-retry'))$('rel-retry').onclick=()=>this.retry()
  }
  mount(){
    $('rel-open').onclick=()=>{$('rel-detail').showModal();this.paint()}
    this.paint()
  }
  ask(payload){
    return new Promise((resolve,reject)=>{
      const w=this.worker
      const fail=()=>{clearTimeout(timer);reject(Error('연결 규칙을 읽을 수 없습니다. 파일 상태를 확인하세요.'))}
      const timer=setTimeout(()=>{w.terminate();fail()},120000)
      w.onmessage=({data})=>{clearTimeout(timer);if(data.error)reject(Error(data.error));else resolve(data.result)}
      w.onerror=fail
      w.postMessage(payload)
    })
  }
  async saved(next,model,values,standardFlow){
    const fields=values.concat(model.derivedEdits||[]).filter(v=>['직접 입력','자동 작성','제안 반영','자동 합계'].includes(v.source))
      .map(e=>({sheet:model.copyTo||e.sheet,addr:e.addr,derived:e.source==='자동 합계'}))
    const changed=fields.concat(this.fields)
    const previous=this.latest
    this.fields=fields
    this.latest=next.file
    if(!changed.length||this.grid.input.siteConflict)return
    const backlog=this.last?.jobs||[]
    // The daily report and monthly book already have a date-aware planner.
    // Do not parse them twice or queue an empty job after a normal ledger save.
    if(standardFlow&&!backlog.length){
      const docs=this.docs(),src=docs.find(r=>r.id===this.id)
      if(src?.k==='ledger'&&!RelCore.select({source:src,changes:changed,standardFlow},docs,[]).length){
        this.last=null
        this.paint()
        return
      }
    }
    const prior=backlog.find(j=>j.id===this.id)
    const jobs=[{id:this.id,hash:next.hash,previous:prior?.previous||previous,
      fields:changed.concat(prior?.fields||[]),held:prior?.changes||prior?.held,standardFlow},
      ...backlog.filter(j=>j.id!==this.id)]
    await this.run(next.hash,jobs)
  }
  async retry(){
    const a=this.grid.auto
    if(a.running)await a.running
    if(this.busy||a.disposed||a.running||a.pending||!this.last?.jobs?.length)return
    const task=this.run(a.expected,[...this.last.jobs])
    a.running=task
    try{await task}finally{a.running=null}
  }
  async run(hash,jobs){
    const state=this.last={flow:true,day:this.day,hash,prefs:this.prefs,pending:true,results:[],jobs:[...jobs]}
    const traces=new Map()
    const seen=new Set([this.id]),docs=this.docs()
    if(this.grid.flow)for(const k of Object.keys(this.grid.flow.targets)){
      const row=this.grid.flow.choose(k).row
      if(row)seen.add(row.id)
    }
    this.busy=true
    this.paint()
    const persist=()=>SheetStore.commit([[this.key,state]])
    try{
      await persist()
      if(typeof DayRelations!=='undefined')await DayRelations.record(this.day,this.id,state,traces)
      for(const job of jobs){
        const source=docs.find(r=>r.id===job.id)
        if(!source)throw Error('원본 연결을 확인하세요.')
        const current=await ExcelLinks.read(job.id)
        if(current.hash!==job.hash||current.g!==source.g||current.k!==source.k)throw Error('연결 원본이 변경되어 자동 반영을 중단했습니다.')
        if(docs.length<2){state.jobs=state.jobs.filter(j=>j!==job);continue}
        this.worker=new Worker('rel-worker.js')
        const {changes,links}=await this.ask({...job,source,file:current.file,docs,day:this.day})
        const earlier=traces.get(job.id)
        traces.set(job.id,{...earlier,hash:job.hash,checks:[...(earlier?.checks||[]),...changes.filter(x=>!x.derived)]})
        const attempt={id:source.id,hash:job.hash,standardFlow:job.standardFlow,changes}
        const plans=[],holds=[]
        const remaining=links.filter(x=>!seen.has(x.id))
        state.jobs=state.jobs.filter(j=>j!==job)
        if(remaining.length){state.jobs.push(attempt);await persist()}
        for(const link of remaining){
          const r=ExcelLinks.rows.get(link.id)
          const target=docs.find(t=>t.id===link.id)
          if(!r||!target||r.error||!r.checked){
            if(link.external||link.table||link.mods.length)holds.push({id:link.id,issues:['연결 파일을 읽을 수 없습니다.']})
            continue
          }
          try{
            const dest=await ExcelLinks.read(r.id)
            if(dest.hash!==target.hash||dest.k!==target.k||dest.g!==target.g||dest.ym!==target.ym)
              throw Error('수정된 파일입니다. 다시 확인하세요.')
            const key='flow:cells:'+dest.id
            let prior=await SheetStore.get(key)||{flow:true,records:{}}
            if(prior.pending){
              prior=prior.pending.hash===dest.hash?prior.pending:prior.before.hash===dest.hash?prior.before:null
              if(!prior)throw Error('저장 도중 문서가 바뀌었습니다. 백업을 확인하세요.')
            }
            const p=await this.ask({target,file:dest.file,link,history:prior.records})
            if(p.hit||p.issues.length)plans.push({...p,id:r.id,k:r.k,hash:dest.hash,key,prior,scope:source.id+'/'+source.ym+'/'+p.scope})
          }catch(e){holds.push({id:r.id,issues:[e.message]})}
        }
        this.worker.terminate()
        this.worker=null
        const chosen=RelCore.choose(plans,this.prefs)
        holds.push(...chosen.holds)
        for(const p of chosen.selected){
          const result={id:p.id,from:job.id,issues:p.issues,matched:p.matched}
          if(p.edits.length||p.formulas)try{
            const follow=await navigator.locks.request('ckpark-flow-'+p.id,()=>this.apply(current,p))
            seen.add(p.id)
            result.count=p.edits.length+p.formulas
            result.lines=[...new Set(p.edits.slice(0,12).map(e=>e.sheet+'!'+e.addr))]
            if(p.formulas)result.lines.push('참조 수식 '+p.formulas+'칸')
            if(follow&&follow.changes.length){
              const i=jobs.findIndex(j=>j.id===follow.id&&state.jobs.includes(j))
              if(i>=0){
                follow.changes=RelCore.merge(jobs[i].changes||[],follow.changes)
                state.jobs=state.jobs.filter(j=>j!==jobs[i])
                jobs[i]=follow
              }else jobs.push(follow)
              state.jobs.push(follow)
            }
          }catch(e){result.issues.push(e.message)}
          if(!result.issues.length)traces.set(p.id,{hash:ExcelLinks.rows.get(p.id)?.hash,checks:p.checks||[],from:job.id})
          if(result.issues.length)holds.push(result)
          else state.results.push(result)
        }
        if(!holds.length)state.jobs=state.jobs.filter(j=>j!==attempt)
        state.results.push(...holds)
        await persist()
      }
      state.pending=false
      await persist()
    }catch(e){
      state.results.push({issues:[e.message||'연관 파일 확인에 실패했습니다.']})
      await persist().catch(()=>{})
    }finally{
      if(typeof DayRelations!=='undefined'){
        try{await DayRelations.record(this.day,this.id,state,traces)}
        catch{state.pending=true;state.results.push({issues:['하루 마감 기록을 저장하지 못했습니다. 저장 공간을 확인하세요.']});await persist().catch(()=>{})}
      }
      this.worker?.terminate()
      this.worker=null
      this.busy=false
      this.paint()
    }
  }
  async apply(source,plan){
    const {id,key,hash,prior}=plan
    const dest=await ExcelLinks.read(id)
    if(dest.hash!==hash||dest.g!==source.g||await dest.handle.isSameEntry(source.handle))throw Error('대상 파일이 변경되었습니다.')
    const blob=await FormExport.create(dest.file,plan)
    const bytes=await blob.arrayBuffer()
    const resultHash=Array.from(new Uint8Array(await crypto.subtle.digest('SHA-256',bytes)),x=>x.toString(16).padStart(2,'0')).join('')
    const pending={flow:true,hash:resultHash,records:{...prior.records,...plan.records}}
    const before={...prior,hash}
    if((await ExcelDisk.snapshot(source.handle)).hash!==source.hash)throw Error('원본 변경을 감지했습니다.')
    await SheetStore.commit([[key,{flow:true,pending,before}]])
    const saved=await ExcelLinks.write(id,hash,blob,this.day,dest.refs)
    if(saved.hash!==resultHash)throw Error('저장한 파일 상태를 확인하세요.')
    const undo=this.undo.get(id)
    if(!undo)this.undo.set(id,{key,before,file:dest.file,expected:resultHash})
    else if(undo.expected===hash)undo.expected=resultHash
    await SheetStore.commit([[key,pending]])
    return {id,hash:resultHash,changes:plan.children||[]}
  }
  async restore(){
    const failed=[]
    for(const [id,u] of [...this.undo].reverse()){
      try{
        await navigator.locks.request('ckpark-flow-'+id,async()=>{
          await ExcelLinks.write(id,u.expected,u.file,this.day,ExcelLinks.rows.get(id).refs)
          await SheetStore.commit([[u.key,u.before]])
        })
      }catch{failed.push(ExcelLinks.rows.get(id)?.name||'연결 문서')}
    }
    if(typeof DayRelations!=='undefined')await DayRelations.undo(this.day,this.id,failed.length>0,this.dayBefore)
    if(!failed.length){
      if(this.before)await SheetStore.commit([[this.key,this.before]])
      else await SheetStore.commit([],[this.key])
    }
    if(failed.length)alert('외부 변경 또는 파일 잠금으로 복원하지 못했습니다.\n'+failed.join('\n'))
  }
}
