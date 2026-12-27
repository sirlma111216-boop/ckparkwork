// Excel-style viewport. Absolute cell addresses are the same ones passed to the
// existing validation, draft, linked-file backup, and ledger automation paths.
class SheetView {
  constructor(grid){
    this.g=grid
    this.rows=new SheetRows(this)
    this.zoom=1
    this.positions=new Map()
    this.calls=new Map()
    this.seq=0
    grid.worker.addEventListener('message',({data})=>{
      const cb=this.calls.get(data.token)
      if(cb){this.calls.delete(data.token);cb(data.value)}
    })
  }
  ask(job,cb){
    this.calls.set(++this.seq,cb)
    this.g.worker.postMessage({...job,token:this.seq})
  }
  dispose(){
    clearTimeout(this.capture)
    this.observer?.disconnect()
    cancelAnimationFrame(this.frame)
    this.calls.clear()
  }
  remember(){
    if(!this.win)return
    if(this.win.clientWidth)this.positions.set(this.p.name,{x:this.win.scrollLeft,y:this.win.scrollTop,addr:this.addr})
    this.dispose()
  }
  column(i){
    let out=''
    for(i++;i;i=Math.floor((i-1)/26))out=String.fromCharCode(65+(i-1)%26)+out
    return out
  }
  coord(a){
    if(!/^[A-Z]{1,3}[1-9]\d{0,6}$/.test(a))return
    const c=[...a.replace(/\d+$/,'')].reduce((n,ch)=>n*26+ch.charCodeAt(0)-64,0)-1
    const r=Number(a.match(/\d+$/)[0])-1
    if(c<(this.p.legacy?256:16384)&&r<(this.p.legacy?65536:1048576))return {r,c}
  }
  addrOf(r,c){return this.column(c)+(r+1)}
  mount(){
    const g=this.g,m=g.model,p=this.p=m.paper
    this.entries=g.cells
    this.clocks=new Set(p.clocks||[])
    this.pendingBlocks=new Set()
    this.blocks=new Set(p.blocks||[])
    this.readonly=p.readOnly||(['ledger','report'].includes(g.input.code)&&!m.sections.length)
    const active=p.name,tabs=p.visible.slice()
    if(m.copyTo)tabs.push(m.copyTo)
    this.tabs=tabs
    const hide=p.hiddenRows.length+p.hiddenCols.length
    const zooms=[.5,.65,.75,.85,.9,1,1.1,1.25,1.5,1.75,2]
    $('sh-host').innerHTML=`<div class="sh-bar">
      <input id="sh-address" aria-label="셀 주소로 이동" spellcheck="false" autocomplete="off" value="A1">
      <span class="sh-fx" aria-hidden="true">fx</span><input id="sh-value" aria-label="선택한 셀 내용" readonly>
      <div class="sh-search"><input id="sh-find" type="search" placeholder="시트에서 찾기" aria-label="시트에서 찾기"><button id="sh-next" title="다음 찾기">찾기</button></div>
      ${hide?`<button id="sh-hidden" aria-pressed="${!!this.showHidden}">${this.showHidden?'원래 숨김 적용':'숨긴 행·열 보기'}</button>`:''}
      <select id="sh-zoom" aria-label="확대 비율">${zooms.map(z=>`<option value="${z}"${z===this.zoom?' selected':''}>${Math.round(z*100)}%</option>`).join('')}</select></div>
      <div id="sh-info">
      ${p.preview?`<b>원본 시트 · 읽기 전용</b> ${p.day?`<button id="sh-day">${esc(p.day)} 작성하기</button>`:''}<button id="sh-return">${esc(m.copyTo||m.sheet)} 작성으로 돌아가기</button>`:
      p.pictures?`<b>이미지 자료 · ${p.pictures.length}장</b> <span>입력 셀이 없는 문서입니다.</span>`:
      m.historic&&!p.readOnly?`<b>기존 시트 · ${esc(m.sheet)} 조회 중</b><span>날짜 복제와 장부 자동 반영은 꺼져 있습니다.</span><button id="sh-original">현재 시트 직접 편집</button>`:
      p.damaged?'<b>시트 데이터 손상 · 읽기 전용으로 표시합니다.</b>':p.protected?'<b>보호된 시트 · 조회만 가능합니다.</b>':this.readonly?'<b>읽기 전용 · 보호 설정 또는 작성 기준을 확인하세요.</b>':
      m.copyTo?`<b>${esc(m.copyTo)} 새 시트</b> · 이전 거래는 비웁니다. <button id="sh-source">기존 ${esc(m.sheet)} 보기</button>
        ${g.input.code==='ledger'?'입력 전 이전 장부의 마감 잔액과 이월액을 확인하세요.':''}`:
      g.recovery?'<b>외부 변경이 있어 임시 사본으로 열었습니다.</b>':'<span>셀을 눌러 입력 · Enter 아래로 · Tab 오른쪽으로</span>'}
      ${p.entryTab?`<button id="sh-entry">입력표로 이동 · ${esc(p.entryTab)}</button>`:''}
      ${p.limited?'<span>일부 서식은 기본 모양으로 표시됩니다.</span>':''}
      <button type="button" id="sh-help">이 칸 설명</button><span id="sh-hint" role="status"></span></div>
      <div id="sh-account" role="status" aria-live="polite" hidden></div>
      <div id="sh-coach" role="region" aria-label="선택한 셀 입력 안내" aria-live="polite" hidden></div>
      <div id="sh-rows" aria-label="시트별 입력 항목"></div><dialog id="sh-picker" aria-label="입력 항목 선택"></dialog>
      <div id="sh-window" tabindex="0" role="grid" aria-label="${esc(active)}" aria-rowcount="${p.rowCount}" aria-colcount="${p.colCount}"><div id="sh-canvas">
        <div id="sh-cells"></div><div id="sh-head"></div><div id="sh-left"></div><div class="sh-corner"></div>
        <textarea id="sh-edit" hidden rows="1" autocomplete="off" spellcheck="false"></textarea>
      </div></div>
      <div class="sh-bottom"><select aria-label="시트 목록" id="sh-list">${tabs.map((n,i)=>`<option value="${i}" ${n===active?'selected':''}>${esc(n)}</option>`).join('')}</select>
      <div id="sh-tabs" role="tablist">${tabs.map((n,i)=>`<button role="tab" aria-selected="${n===active}" data-tab="${i}">${esc(n)}${n===m.copyTo?' · 새 시트':''}</button>`).join('')}</div></div>`
    this.win=$('sh-window')
    this.body=$('sh-canvas')
    this.edit=$('sh-edit')
    if($('sh-original'))$('sh-original').onclick=()=>g.editOriginal(p.sheet)
    if($('sh-entry'))$('sh-entry').onclick=()=>m.historic?g.editOriginal(p.entryTab):this.tab(p.entryTab)
    if(p.pictures)this.pictures(p)
    $('sh-list').onchange=e=>this.tab(tabs[+e.target.value])
    $('sh-tabs').onclick=e=>{if(e.target.dataset.tab)this.tab(tabs[+e.target.dataset.tab])}
    $('sh-tabs').onwheel=e=>{if(e.deltaY&&$('sh-tabs').scrollWidth>$('sh-tabs').clientWidth){e.preventDefault();$('sh-tabs').scrollLeft+=e.deltaY}}
    if($('sh-source'))$('sh-source').onclick=()=>this.tab(m.sheet)
    if($('sh-return'))$('sh-return').onclick=()=>this.tab(m.copyTo||m.sheet)
    if($('sh-day'))$('sh-day').onclick=()=>g.editDay(p.sheet,p.day)
    $('sh-native').onclick=()=>this.mode(false)
    $('sh-tools').onclick=()=>this.mode(true)
    $('sh-zoom').onchange=e=>{
      const prev=this.zoom
      this.zoom=+e.target.value
      this.body.style.zoom=this.zoom
      this.win.scrollTo(this.win.scrollLeft*this.zoom/prev,this.win.scrollTop*this.zoom/prev)
      this.draw()
    }
    if($('sh-hidden'))$('sh-hidden').onclick=()=>this.toggle()
    $('sh-help').onclick=()=>SheetGuide.show(this,this.addr)
    $('sh-value').onclick=()=>SheetGuide.show(this,this.addr)
    $('sh-value').title='선택한 칸의 수식과 값 보기 · 눌러서 입력 방법 확인'
    $('sh-address').onfocus=e=>e.target.select()
    $('sh-address').onkeydown=e=>{
      if(e.key==='Enter'){
        e.preventDefault()
        const addr=e.target.value.trim().toUpperCase().replaceAll('$','')
        if(!this.coord(addr))return this.info('셀 주소를 확인하세요.')
        this.go(addr)
      }
    }
    const search=()=>{
      const query=$('sh-find').value.trim()
      if(!query)return
      this.ask({query,last:this.addr},a=>a?this.go(a):this.info('일치하는 셀이 없습니다.'))
    }
    $('sh-next').onclick=search
    $('sh-find').onkeydown=e=>{if(e.key==='Enter')search()}
    this.win.onscroll=()=>this.schedule()
    this.win.onpointerdown=e=>{
      // A commit can repaint the grid before the following click is dispatched.
      const cell=e.target.closest('[data-addr]')
      if(e.pointerType==='mouse'&&e.button===0&&cell&&!this.edit.hidden){
        e.preventDefault()
        const a=cell.dataset.addr
        if(this.commit()){this.choose(a);this.begin()}
      }
    }
    this.win.onclick=e=>{
      const cell=e.target.closest('[data-addr]')
      if(cell&&this.edit.hidden){this.choose(cell.dataset.addr);this.begin()}
    }
    this.win.onkeydown=e=>this.key(e)
    this.win.onpaste=e=>this.paste(e)
    this.edit.onblur=()=>this.commit()
    this.edit.oninput=()=>{
      $('sh-value').value=this.edit.value
      if(!g.auto)return
      clearTimeout(this.capture)
      const a=this.addr
      this.capture=setTimeout(()=>{
        if(!this.composing&&!this.edit.hidden&&this.addr===a){
          try{
            this.record([this.parse(a,this.edit.value)])
            this.captured=this.edit.value
          }catch(e){this.info(e.message)}
        }
      },500)
    }
    this.edit.oncompositionstart=()=>this.composing=true
    this.edit.oncompositionend=()=>this.composing=false
    this.body.style.zoom=this.zoom
    const pos=this.positions.get(p.name)
    this.addr=pos?.addr||'A1'
    this.rows.mount()
    this.rows.highlight()
    SheetGuide.checkAccounts(this)
    this.layout()
    this.mode(!!this.tools)
    if(!this.tools){
      this.win.scrollTo(pos?.x||0,pos?.y||0)
      this.draw()
    }
    this.observer=new ResizeObserver(()=>this.schedule())
    this.observer.observe(this.win)
  }
  pictures(p){
    const frame=document.createElement('div')
    frame.id='sh-pictures'
    this.win.after(frame)
    this.win.hidden=true
    $('sh-host').querySelector('.sh-bar').hidden=true
    for(const [i,blob] of p.pictures.entries()){
      const canvas=document.createElement('canvas')
      canvas.setAttribute('aria-label','원본 이미지 '+(i+1))
      frame.append(canvas)
      createImageBitmap(blob).then(bitmap=>{
        try{
          if(!canvas.isConnected)return
          canvas.width=bitmap.width
          canvas.height=bitmap.height
          canvas.getContext('2d').drawImage(bitmap,0,0)
          canvas.onclick=()=>canvas.classList.toggle('full')
        }finally{bitmap.close()}
      }).catch(()=>canvas.replaceWith('이미지를 표시할 수 없습니다. Excel에서 원본을 확인하세요.'))
    }
  }
  mode(tools){
    const g=this.g
    if(tools&&this.p.preview){
      this.tools=true
      g.recalc(()=>{g.preview=''})
      return
    }
    this.tools=tools
    $('fs-save').disabled=!!(this.p.preview||this.p.pictures||g.model.historic)
    $('fs-download').disabled=!!this.p.preview
    $('sh-host').hidden=tools
    $('sh-support').hidden=!tools
    $('sh-native').setAttribute('aria-pressed',!tools)
    $('sh-tools').setAttribute('aria-pressed',tools)
    g.root.scrollTop=0
    if(!tools){
      const selected=$('sh-tabs').querySelector('[aria-selected=true]')
      if(selected)$('sh-tabs').scrollLeft=Math.max(0,selected.offsetLeft-150)
      this.draw()
    }else if(this.needsPaint){
      this.needsPaint=false
      g.paint()
      return
    }
    if(g.needsRefresh&&!g.working&&!g.auto?.running)g.recalc()
  }
  tab(name){
    const g=this.g,m=g.model
    if(g.working||!name||name===this.p.name)return
    if(g.auto?.running||g.auto?.pending){
      $('sh-list').value=this.tabs.indexOf(this.p.name)
      return this.info('현재 시트 저장이 끝난 뒤 이동하세요.')
    }
    if(m.copyTo||!m.historic&&['ledger','report'].includes(g.input.code)){
      g.recalc(()=>{g.preview=name===(m.copyTo||m.sheet)?'':name})
    }else{
      $('fs-sheet').value=m.sheets.indexOf(name)
      $('fs-sheet').dispatchEvent(new Event('change'))
    }
  }
  info(msg){$('sh-hint').textContent=msg}
  schedule(){
    cancelAnimationFrame(this.frame)
    this.frame=requestAnimationFrame(()=>this.draw())
  }
  layout(){
    const p=this.p
    const axis=(n,values,hidden,size,base,max)=>{
      const x=new Float64Array(n+1)
      x[0]=base
      for(let i=0;i<n;i++)x[i+1]=x[i]+Math.max(1,Math.min(max,values[i]||size))
      if(!this.showHidden&&hidden.length){
        const skip=new Set(hidden)
        let offset=0,previous=base
        for(let i=0;i<n;i++){
          const end=x[i+1]
          if(skip.has(i))offset+=end-previous
          x[i+1]-=offset
          previous=end
        }
      }
      return x
    }
    this.x=axis(p.colCount,p.cols,p.hiddenCols,76,46,1500)
    this.y=axis(p.rowCount,p.rows,p.hiddenRows.filter(i=>!this.rows.shown.has(i+1)),22,25,600)
    this.body.style.width=this.x.at(-1)+'px'
    this.body.style.height=this.y.at(-1)+'px'
    this.spans=new Map()
    for(const {s,e} of p.merges)this.spans.set(this.addrOf(s.r,s.c),e)
  }
  toggle(){
    const top=this.index(this.y,this.win.scrollTop/this.zoom+25)
    if(this.showHidden)this.rows.shown.clear()
    this.showHidden=!this.showHidden
    const btn=$('sh-hidden')
    btn.textContent=this.showHidden?'원래 숨김 적용':'숨긴 행·열 보기'
    btn.setAttribute('aria-pressed',this.showHidden)
    this.layout()
    this.win.scrollTop=(this.y[top]-25)*this.zoom
    this.draw()
  }
  index(a,v){
    let lo=0,hi=a.length-1
    while(lo<hi){const mid=(lo+hi)>>1;if(a[mid+1]<=v)lo=mid+1;else hi=mid}
    return Math.min(lo,a.length-2)
  }
  visible(a,from,to){
    const out=[]
    for(let i=this.index(a,from);i<a.length-1&&a[i]<to&&out.length<400;){
      if(a[i+1]>a[i]){out.push(i);i++}
      else i=Math.max(i+1,this.index(a,a[i]))
    }
    return out
  }
  need(r,c){
    if(!this.blocks.size)return false
    const block=Math.floor(r/180)+':'+Math.floor(c/40)
    if(!this.blocks.has(block))return false
    if(!this.pendingBlocks.has(block)){
      this.pendingBlocks.add(block)
      this.ask({block},v=>{
        this.pendingBlocks.delete(block)
        if(!v)return this.info('범위를 읽지 못했습니다. 다시 열어 주세요.')
        Object.assign(this.p.cells,v.cells)
        Object.assign(this.p.css,v.formats)
        this.blocks.delete(block)
        this.schedule()
      })
    }
    return true
  }
  box(r,c,end){
    const w=this.x[(end?.c??c)+1]-this.x[c],h=this.y[(end?.r??r)+1]-this.y[r]
    return `left:${this.x[c]}px;top:${this.y[r]}px;width:${w}px;height:${h}px;`
  }
  draw(){
    if(this.tools||!this.win?.isConnected||!this.win.clientWidth)return
    const p=this.p,g=this.g,z=this.zoom
    const dx=this.win.scrollLeft/z,dy=this.win.scrollTop/z
    const rows=this.visible(this.y,dy-90,dy+this.win.clientHeight/z+100)
    const cols=this.visible(this.x,dx-120,dx+this.win.clientWidth/z+140)
    const blocked=new Set(),parts=[]
    const active=this.coord(this.addr)
    const position=(a,b,i)=>`${a[i]}px;${b}:${a[i+1]-a[i]}px`
    $('sh-head').style.top=dy+'px'
    $('sh-head').innerHTML=cols.map(i=>`<span class="${active?.c===i?'sh-at':''}" style="left:${position(this.x,'width',i)}">${this.column(i)}</span>`).join('')
    $('sh-left').style.left=dx+'px'
    $('sh-left').innerHTML=rows.map(i=>`<span class="${active?.r===i?'sh-at':''}" style="top:${position(this.y,'height',i)}">${i+1}</span>`).join('')
    this.body.querySelector('.sh-corner').style.cssText=`top:${dy}px;left:${dx}px`
    const append=(r,c,end)=>{
      const addr=this.addrOf(r,c),loaded=!this.need(r,c)
      const value=p.cells[addr],change=this.change(addr)
      const style=p.styles[p.css[addr]??(p.legacy?15:0)]||''
      const right=typeof (change?.raw??value?.v)==='number'
      const shown=!loaded?'…':change&&String(change.raw)!==String(value?.raw??value?.v)?change.value:value?.w??''
      const label=String(shown??'')
      const tip=(value?.note||'')+(value?.stale?' · Excel에서 다시 계산':'')
      // Excel lets an unwrapped label extend across empty neighbors. Do not
      // reveal text under another cell, a hidden column, or a merged area.
      let spill=''
      if(!end&&!right&&label&&!/white-space|text-align:(center|right)/.test(style)){
        let k=c+1
        while(k<Math.min(p.colCount,c+20)&&!blocked.has(r*16384+k)&&this.x[k+1]>this.x[k]){
          const next=this.addrOf(r,k)
          if(this.need(r,k)||this.change(next)||p.cells[next]?.w||p.cells[next]?.f)break
          k++
        }
        if(k>c+1)spill='overflow:visible;--spill:'+Math.max(0,this.x[k]-this.x[c]-6)+'px;'
      }
      const cls=`sh-cell${spill?' sh-spill':''}${right?' sh-right':''}${value?.stale?' sh-stale':''}${value?.note?' sh-note':''}${addr===this.addr?' sh-focus':''}${change&&change.source==='직접 입력'?' sh-changed':''}${this.accountFlags?.has(addr)?' sh-account-error':''}`
      const align=style.includes('vertical-align:top')?'start':style.includes('vertical-align:middle')?'center':'end'
      parts.push(`<div role="gridcell" data-addr="${addr}" aria-label="셀 ${addr}" title="${esc(tip||label)}" class="${cls}" style="${this.box(r,c,end)}align-items:${align};${spill}${esc(style)}"><span>${esc(label)}</span></div>`)
    }
    for(const {s,e} of p.merges){
      if(e.r<rows[0]||s.r>rows.at(-1)||e.c<cols[0]||s.c>cols.at(-1))continue
      if(!(this.x[e.c+1]>this.x[s.c]&&this.y[e.r+1]>this.y[s.r]))continue
      for(const r of rows)if(r>=s.r&&r<=e.r)for(const c of cols)if(c>=s.c&&c<=e.c)blocked.add(r*16384+c)
      append(s.r,s.c,e)
    }
    for(const r of rows)for(const c of cols)if(!blocked.has(r*16384+c))append(r,c)
    for(const a of p.approvals){
      if(a.c>=p.colCount||a.r>=p.rowCount)continue
      parts.push(`<div class="sh-sign" style="top:${this.y[a.r]+a.y}px;left:${this.x[a.c]+a.x}px;width:${a.width}px;height:${a.height}px">${a.labels.map(t=>`<div><span>${esc(t)}</span></div>`).join('')}</div>`)
    }
    $('sh-cells').innerHTML=parts.join('')
    this.choose(this.addr,false)
  }
  change(addr){return this.p.preview?null:this.g.edits.get(this.g.key({sheet:this.p.sheet,addr}))}
  field(addr){
    const g=this.g,p=this.p,item=p.cells[addr]||{},sheet=p.sheet
    const specific=this.entries.get(g.key({sheet,addr}))
    const type=this.clocks.has(addr)?'time':specific?.type||(item.date?'date':item.t==='n'||item.numeric?'number':'text')
    const original=type==='date'&&Number.isFinite(item.v)&&Math.abs(item.v)<10000000?new Date((Math.floor(item.v)+(g.model.old?1462:0)-25569)*86400000).toISOString().slice(0,10):item.v??''
    const locked=this.readonly||item.lock||!!item.f||specific?.locked||g.fixedDate({sheet,addr})||p.legacy&&!p.cells[addr]&&p.css[addr]==null
    if(type==='time'){
      const show=x=>Number.isFinite(x)&&x>=0&&x<1?new Date(Math.round(x*86400)*1000).toISOString().slice(11,Math.round(x*86400)%60?19:16):x
      return {sheet,addr,type,locked,original:show(original),value:show(this.change(addr)?.value??original)}
    }
    return {sheet,addr,type,locked,original:specific?.original??original,value:this.change(addr)?.value??specific?.value??original}
  }
  choose(addr,focus=true){
    if(this.addr!==addr){
      if(!$('sh-coach').hidden)$('sh-coach').hidden=true
      this.body.querySelector('.sh-focus')?.classList.remove('sh-focus')
      this.body.querySelector(`[data-addr="${addr}"]`)?.classList.add('sh-focus')
    }
    this.addr=addr
    this.rows.highlight()
    const item=this.p.cells[addr]
    $('sh-address').value=addr
    $('sh-value').value=item?.f?'='+item.f:this.p.preview?item?.w??'':this.field(addr).value
    this.info(item?.stale?'Excel에서 다시 계산할 수식 · 최근 저장값 표시':item?.note||'')
    if(focus&&this.edit.hidden)this.win.focus({preventScroll:true})
  }
  go(addr){
    const q=this.coord(addr)
    if(!q)return
    const {r,c}=q
    if(r>=this.p.rowCount||c>=this.p.colCount){
      this.p.rowCount=Math.max(this.p.rowCount,r+1)
      this.p.colCount=Math.max(this.p.colCount,c+1)
      this.layout()
    }
    if(this.y[r]===this.y[r+1]){
      this.rows.shown.add(r+1)
      this.layout()
    }
    if(this.x[c]===this.x[c+1])this.toggle()
    const span=this.p.merges.find(({s,e})=>r>=s.r&&r<=e.r&&c>=s.c&&c<=e.c)
    if(span)addr=this.addrOf(span.s.r,span.s.c)
    const move=(arr,i,offset,size,first)=>{
      const v=arr[i]*this.zoom,w=arr[i+1]*this.zoom
      return v<offset+first*this.zoom?v-first*this.zoom:w>offset+size?Math.min(v-first*this.zoom,w-size+4):offset
    }
    this.win.scrollTo(move(this.x,c,this.win.scrollLeft,this.win.clientWidth,46),move(this.y,r,this.win.scrollTop,this.win.clientHeight,25))
    this.choose(addr)
    this.draw()
    if(this.field(addr).locked)SheetGuide.show(this,addr)
  }
  begin(replace){
    const a=this.addr,q=this.coord(a),f=this.field(a)
    if(!q||this.need(q.r,q.c)||this.g.working)return
    if(f.locked){
      SheetGuide.show(this,a)
      this.info(this.p.cells[a]?.stale?'Excel에서 다시 계산할 수식 · 최근 저장값 표시':this.p.cells[a]?.f?'수식 셀 · 입력 보호':'읽기 전용 셀')
      return
    }
    clearTimeout(this.g.timer)
    const el=this.edit
    this.before=this.change(a)
    this.captured=undefined
    el.style.cssText=this.box(q.r,q.c,this.spans.get(a))
    el.hidden=false
    el.setAttribute('aria-label',a+' 입력')
    el.value=replace??f.value
    el.inputMode=f.type==='number'?'decimal':'text'
    el.focus({preventScroll:true})
    if(replace==null)el.select()
  }
  parse(addr,value){
    const c=this.field(addr)
    if(c.locked){SheetGuide.show(this,addr);throw Error(addr+' 입력 안내를 확인하세요.')}
    if(value.length>32767)throw Error(addr+' 입력 길이를 줄여 주세요.')
    const v=this.p.cells[addr]
    if(c.type!=='time'&&!this.entries.has(this.g.key(c))&&(!v||v.t==='z'||!v.t)&&!v?.date&&/^-?(?:[1-9]\d{0,14}|0)(?:\.\d+)?$/.test(value.replaceAll(',','')))c.type='number'
    const raw=this.g.raw(c,value)
    return {c,value:c.type==='number'?raw:value}
  }
  record(list){
    const g=this.g
    for(const {c,value} of list)g.set(c,value,'직접 입력')
    g.needsRefresh=true
    g.auto?.changed()
    g.status()
    SheetGuide.checkAccounts(this)
    this.draw()
    clearTimeout(g.timer)
    g.timer=setTimeout(()=>{
      if(!g.working&&g.root.open&&this.edit.hidden&&!g.root.querySelector('input:focus,textarea:focus,select:focus')&&g.needsRefresh)g.recalc()
    },380)
  }
  commit(){
    const el=this.edit
    clearTimeout(this.capture)
    if(el.hidden)return true
    const addr=this.addr,value=el.value
    el.hidden=true
    if(value===this.captured||value===String(this.field(addr).value??'')){
      if(this.captured!==undefined&&this.p!==this.g.model.paper){
        this.p=this.g.model.paper
        this.entries=this.g.cells
        this.blocks=new Set(this.p.blocks||[])
        this.pendingBlocks.clear()
        this.needsPaint=true
        this.rows.mount()
        this.rows.highlight()
        SheetGuide.checkAccounts(this)
        this.layout()
        this.draw()
      }
      return true
    }
    try{this.record([this.parse(addr,value)]);return true}
    catch(e){this.info(e.message);$('sh-value').value=this.field(addr).value;return false}
  }
  key(e){
    if(e.isComposing||e.keyCode===229)return
    const key=e.key,editing=!this.edit.hidden
    if(key==='F1'){e.preventDefault();SheetGuide.show(this,this.addr);return}
    if((e.ctrlKey||e.metaKey)&&key.toLowerCase()==='f'){e.preventDefault();$('sh-find').focus();return}
    if(editing&&key==='Escape'){
      e.preventDefault();e.stopPropagation()
      clearTimeout(this.capture)
      this.edit.hidden=true
      if(this.captured!==undefined){
        const g=this.g,k=g.key({sheet:this.p.sheet,addr:this.addr})
        if(this.before)g.edits.set(k,this.before)
        else g.edits.delete(k)
        this.record([])
      }
      this.choose(this.addr)
      return
    }
    if(editing&&(key==='Enter'&&e.altKey||!['Enter','Tab'].includes(key)))return
    if(e.metaKey||e.ctrlKey||e.altKey)return
    if(['ArrowRight','ArrowLeft','ArrowUp','ArrowDown','Enter','Tab'].includes(key)){
      e.preventDefault()
      if(!this.commit())return
      const {r,c}=this.coord(this.addr)
      const horizontal=['ArrowRight','ArrowLeft','Tab'].includes(key)
      const forward=['Enter','Tab'].includes(key)?!e.shiftKey:['ArrowRight','ArrowDown'].includes(key)
      const a=horizontal?this.x:this.y
      let i=horizontal?c:r
      const end=this.spans.get(this.addr)
      if(forward&&end)i=horizontal?end.c:end.r
      do{i+=forward?1:-1}while(i>=0&&i<a.length-1&&a[i+1]===a[i])
      if(i>=0&&i<a.length-1)this.go(horizontal?this.addrOf(r,i):this.addrOf(i,c))
      else this.choose(this.addr)
      return
    }
    if(key==='F2'||key.length===1||key==='Backspace'||key==='Delete'){
      e.preventDefault()
      this.begin(key==='F2'?undefined:key.length===1?key:'')
      if(key==='Delete'){this.commit();this.choose(this.addr)}
    }
  }
  paste(e){
    const t=e.clipboardData?.getData('text/plain')
    if(!t||!this.edit.hidden&&!/[\t\n]/.test(t))return
    e.preventDefault()
    if(this.g.working)return
    const {r,c}=this.coord(this.addr)
    const rows=t.replace(/\r/g,'').replace(/\n$/,'').split('\n')
    try{
      const list=[]
      let y=r
      for(const row of rows){
        let x=c
        for(const v of row.split('\t')){
          if(list.length>=5000||x>=this.p.colCount||y>=this.p.rowCount)throw Error('시트 범위 안에서 한 번에 5,000칸까지 붙여넣으세요.')
          if(this.need(y,x))throw Error('범위를 읽는 중입니다. 다시 붙여넣으세요.')
          if(this.p.merges.some(({s,e})=>x>=s.c&&x<=e.c&&y>=s.r&&y<=e.r&&(x!==s.c||y!==s.r)))throw Error('병합 범위를 피해서 붙여넣으세요.')
          list.push(this.parse(this.addrOf(y,x),v))
          do{x++}while(x<this.p.colCount&&this.x[x]===this.x[x+1])
        }
        do{y++}while(y<this.p.rowCount&&this.y[y]===this.y[y+1])
      }
      this.edit.hidden=true
      this.record(list)
      this.choose(this.addr)
    }catch(err){this.info(err.message)}
  }
}
