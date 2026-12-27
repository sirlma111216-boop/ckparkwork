// Serialize saves for a single editor. Each generation is built from an immutable
// opening snapshot plus ALL edits, so a second keystroke cannot clone a second tab.
class FormAutoSave {
  constructor(grid,draft){
    this.grid=grid
    this.expected=grid.input.diskHash
    this.version=0
    this.saved=0
    this.message='PC 파일 연결됨 · 입력하면 자동 저장'
    this.blocked=false
    if(draft?.linked){
      this.changed()
      clearTimeout(this.timer)
      this.blocked=true
      this.message='미반영 입력 복구 · 확인한 뒤 지금 저장하세요.'
    }
  }
  get pending(){return this.saved!==this.version}
  status(message){
    this.message=message
    if($('lk-state')){
      $('lk-state').textContent=message
      $('lk-state').classList.toggle('late',this.blocked)
    }
  }
  dispose(){this.disposed=true;clearTimeout(this.timer)}
  changed(){
    this.version++
    this.grid.dirty=true
    clearTimeout(this.timer)
    if(!this.blocked)this.status('수정 중 · PC 저장 대기')
    this.timer=setTimeout(()=>this.flush(),950)
  }
  async flush(force=false){
    clearTimeout(this.timer)
    this.timer=null
    while(this.running){
      await this.running
      if(this.blocked&&!force)return false
    }
    if(this.disposed)return false
    if(force)this.blocked=false
    if(!this.pending)return true
    if(this.grid.working){
      this.timer=setTimeout(()=>this.flush(),300)
      return false
    }
    const run=this.store()
    this.running=run
    try{return await run}
    finally{
      if(this.running===run)this.running=null
      if(this.pending&&!this.blocked&&!this.timer&&!this.disposed)this.timer=setTimeout(()=>this.flush(),400)
    }
  }
  async store(){
    const g=this.grid,v=this.version
    const snap={linked:true,draft:true,cleanMonth:!!g.cleanMonth,changes:[...g.edits],sheet:g.sheet,manual:g.manual,
      original:g.input.file,expected:this.expected,day:g.input.day}
    let checkpoint=false
    try{
      await SheetStore.commit([[g.draftId,snap]])
      checkpoint=true
      if(this.blocked)return false
      if(v!==this.version)return false
      if(g.working){this.timer=setTimeout(()=>this.flush(),350);return false}
      this.status('PC 엑셀에 저장 중…')
      let model=g.model
      if(g.needsRefresh){
        g.working=true
        try{model=await g.request()}finally{g.working=false}
        if(v!==this.version)return false
        g.model=model
        g.needsRefresh=false
        if(!g.root.querySelector('input:focus,textarea:focus,select:focus')){
          const pos=g.root.scrollTop
          g.paint();g.root.scrollTop=pos
        }
      }
      const values=snap.changes.map(([,item])=>item)
      const blob=values.length||model.copyTo||model.derivedEdits?.length||model.resetMonth?.length?await FormExport.create(snap.original,g.changes(model,values)):snap.original
      if(v!==this.version)return false
      const next=await ExcelLinks.write(g.input.linkId,this.expected,blob,snap.day,g.input.refIds)
      this.expected=next.hash
      this.saved=v
      this.written=true
      if(g.flow&&!model.historic&&!model.generic&&v===this.version){
        this.status('경리일보 저장 완료 · 연관 장부 확인 중')
        const edited=values.filter(x=>x.sheet===model.sheet&&['직접 입력','자동 작성','제안 반영'].includes(x.source)).map(x=>x.addr)
        await g.flow.sync(next,model.copyTo||model.sheet,edited)
      }
      if(g.related){
        this.status('PC 저장 완료 · 연관 문서 대조 중')
        await g.related.saved(next,model,values,!!g.flow&&!model.historic&&!model.generic)
      }
      if(v===this.version){
        g.dirty=false
        await SheetStore.commit([],[g.draftId])
        if(v!==this.version)return false
        g.status()
        this.status('PC 저장 완료 · '+new Date().toLocaleTimeString('ko-KR'))
        return true
      }
      return false
    }catch(e){
      this.blocked=true
      g.dirty=true
      const reason=e.name==='Error'?e.message:'브라우저 저장 공간과 파일 권한을 확인하세요.'
      this.status(reason+(checkpoint?' 입력은 이 브라우저에 임시 보관했습니다.':' 사본을 내려받아 보관하세요.'))
      return false
    }
  }
  async finish(){
    if(this.running)await this.running
    if(!this.pending)return true
    if(!this.blocked&&await this.flush())return true
    if(this.grid.working)return false
    if(this.blocked){
      await this.flush()
      return confirm(this.message+'\nPC에 반영되지 않았습니다. 이 창을 닫을까요?')
    }
    return false
  }
}
