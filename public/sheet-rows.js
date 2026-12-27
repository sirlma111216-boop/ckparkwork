// Row choices point into the original Excel grid. Merely visiting a row never
// stages a change or changes the file's hidden state.
class SheetRows {
  constructor(view){
    this.view=view
    this.ranges=Object.create(null)
    this.revealed=new Map()
  }
  async load(){
    const g=this.view.g
    this.key='ranges:'+JSON.stringify([g.input.linkId||g.draftId?.replace(/:\d{4}-\d\d-\d\d$/,''),g.input.linkId?'':g.input.file.name])
    try{Object.assign(this.ranges,(await SheetStore.get(this.key))?.ranges)}catch{}
  }
  mount(){
    const v=this.view,p=v.p,bar=$('sh-rows')
    if(!this.revealed.has(p.name))this.revealed.set(p.name,new Set())
    this.shown=this.revealed.get(p.name)
    if(v.readonly&&(!p.protected&&!v.g.model.historic||!p.groups?.length)){bar.hidden=true;return}
    bar.hidden=false
    const groups=p.groups||[]
    const buttons=[]
    // Some sheets use several column layouts for a single list. Distinguish
    // them by the actual Excel coordinates instead of inventing new labels.
    for(const g of groups){
      const {title,role,count,inferred,items}=g
      const label=groups.some(h=>h!==g&&h.title===title)?title+' · '+items[0].col+items[0].r:title
      const i=buttons.length
      const status=g.readOnly||v.readonly?'조회 '+items.length+'개':role==='checklist'?count+'/'+items.length+' 완료':count+(inferred?'행':'건')
      const canAdd=!g.readOnly&&!v.readonly&&items.some(x=>x.blank)
      buttons.push(`<button type="button" data-items="${i}" data-role="${esc(role)}" aria-label="${esc(label)} ${status} 보기"><span>${esc(label)}</span><b>${status}</b><i aria-hidden="true">${canAdd?'＋':'›'}</i></button>`)
    }
    bar.innerHTML=buttons.join('')+(v.readonly?'':`<button type="button" id="sh-ranges">${this.ranges[p.sheet]?.length?'입력 범위 관리':'＋ 범위 추가 (선택)'}</button>`)
    if(groups.some(g=>!g.inferred))bar.insertAdjacentHTML('beforeend','<button type="button" id="sh-erase" hidden>선택 내역 비우기</button>')
    bar.scrollLeft=this.scroll||0
    bar.onscroll=()=>this.scroll=bar.scrollLeft
    bar.onwheel=e=>{
      if(e.deltaY&&bar.scrollWidth>bar.clientWidth){e.preventDefault();bar.scrollLeft+=e.deltaY}
    }
    bar.onclick=async e=>{
      const btn=e.target.closest('button')
      if(!btn||!v.commit()||v.g.working)return
      const index=btn.dataset.items
      if(v.g.needsRefresh&&!await v.g.recalc())return
      if(btn.id==='sh-ranges')return this.configure()
      if(btn.id==='sh-erase')return this.erase()
      const group=v.p.groups?.[index]
      if(group)this.open(group)
    }
  }
  selected(){
    const v=this.view,r=v.coord(v.addr)?.r+1
    for(const group of v.p?.groups||[]){
      if(group.inferred)continue
      const item=group.items.find(i=>i.r===r&&(i.complete||i.partial))
      if(item)return {group,r}
    }
  }
  highlight(){
    if($('sh-erase'))$('sh-erase').hidden=!this.selected()
  }
  erase(){
    const v=this.view,hit=this.selected()
    if(!hit)return
    const {group,r}=hit
    const monthly=v.g.input.code==='ledger'&&[1,3].includes(v.g.input.g)&&
      ['income','expense'].includes(group.role)&&group.inputs.join('')==='ACGKSW'
    // The first line of a merged account block owns the label of every
    // transaction below it. Erasing a transaction must not erase that label.
    const cells=group.inputs.filter(c=>!monthly||c!=='A').map(c=>c+r)
    if(cells.some(a=>{const q=v.coord(a);return v.need(q.r,q.c)}))return v.info('셀을 읽은 다음 다시 선택하세요.')
    if(group.keys.some(c=>v.field(c+r).locked))return v.info('수식이 있는 항목은 비울 수 없습니다.')
    const list=cells.filter(a=>!v.field(a).locked&&String(v.field(a).value??'').trim()!=='')
    const note=monthly?'계좌 구분과 다른 행은 유지됩니다.':'이 행의 분류와 비고도 지웁니다. 수식과 다른 행은 유지됩니다.'
    if(!list.length||!confirm(`${group.title} ${r}행의 입력값을 비울까요?\n${list.join(', ')}\n${note}`))return
    this.shown.delete(r)
    v.record(list.map(a=>v.parse(a,'')))
    v.g.recalc()
  }
  panel(title,body){
    const el=$('sh-picker')
    el.innerHTML=`<div class="sr-heading"><strong>${esc(title)}</strong><button type="button" aria-label="창 닫기" id="sr-close">닫기 ×</button></div>${body}`
    $('sr-close').onclick=()=>el.close()
    el.oncancel=e=>{e.preventDefault();el.close()}
    el.showModal()
    return el
  }
  open(group){
    const v=this.view,day=v.g.input.day,{title,items,inferred,role}=group
    const checklist=role==='checklist',readOnly=group.readOnly||v.readonly
    const site=v.g.input.code==='ledger'&&[1,3].includes(v.g.input.g)&&['income','expense'].includes(role)&&group.inputs.join('')==='ACGKSW'
    const dated=items.some(x=>x.day)
    const dayOnly=items.some(x=>/^\d\d일$/.test(x.day))
    const matches=(x,day)=>day&&(x.day===day||x.day===day.slice(-2)+'일')
    const free=!readOnly&&items.find(x=>x.blank&&!x.day),remaining=items.filter(x=>!x.complete&&!x.partial).length
    const summary=readOnly?'조회용 목록 · '+items.length+'개':checklist?'완료 '+group.count+'건 · 미완료 '+remaining+'건':
      `${inferred?'입력값이 있는 행':'기록'} ${group.count}${inferred?'행':'건'} · ${inferred?'기준 칸이 빈 행':'미입력'} ${remaining}${inferred?'행':'건'}`
    const panel=this.panel(title,`<div id="sr-original"><p>${esc(v.p.name)} · ${summary}</p>
      <div class="sr-filters"><input id="sr-search" type="search" placeholder="항목명 또는 행 번호 찾기" aria-label="항목명 또는 행 번호 찾기">
      <select id="sr-mode" aria-label="표시할 내역">${readOnly?'':`<option value="free">${checklist?'미완료':'미입력'}</option><option value="filled">${checklist?'완료':'입력 내역'}</option>`}${dated?`<option value="day">날짜별</option>`:''}<option value="all">전체</option></select></div>
      ${dated?`<label id="sr-date">${dayOnly?'이 시트의 일자':'기준일'}<input type="date" id="sr-day" value="${esc(day)}"></label>`:''}
      ${!readOnly&&!checklist?site?'<p class="sr-tip">기존 거래는 ‘입력 내역’에서 찾아 행을 누르세요. C열 날짜, G열 계정, K열 내역, S열 금액을 확인하세요. 병합된 A열 계좌는 여러 거래가 함께 사용합니다.</p>':'<p class="sr-tip">이미 있는 항목을 수정할 때는 ‘입력 내역’을 선택하세요. 행을 누르면 원본 셀로 이동하며 ‘이 칸 설명’에서 입력 방법을 볼 수 있습니다.</p>':''}
      ${free?`<button id="sr-new" type="button">＋ ${role==='custom'?'첫 빈 칸':'빈 행에 직접 입력'} · ${esc(free.col)}${free.r}</button>`:''}
      <div id="sr-list"></div><small>${readOnly?'조회할 원본 셀로 이동합니다.':checklist?'업무를 누르면 해당 날짜의 체크 칸으로 이동합니다.':inferred?'선택한 셀로 이동합니다. 원본의 날짜와 집계 범위를 확인하세요.':'원본 양식의 항목을 고르거나 빈 행에 입력하세요. 항목을 누르면 해당 행만 펼쳐집니다.'}</small></div>`)
    const jump=item=>{
      panel.close()
      this.shown.add(item.r)
      v.layout()
      v.go(item.col+item.r)
      if(!readOnly&&!checklist&&!item.complete&&!item.partial)v.begin()
    }
    const list=$('sr-list'),mode=$('sr-mode'),search=$('sr-search')
    mode.value=dated&&items.some(x=>matches(x,day))?'day':readOnly||checklist?'all':remaining?'free':'filled'
    if($('sr-new'))$('sr-new').onclick=()=>jump(free)
    const render=()=>{
      if(dated)$('sr-date').hidden=mode.value!=='day'
      const q=search.value.toLowerCase().replace(/[\s,]/g,'')
      const filtered=items.filter(x=>{
        const used=x.complete||x.partial
        if(mode.value==='day'&&!matches(x,$('sr-day').value)||mode.value==='free'&&used||mode.value==='filled'&&!used)return false
        return !q||`${x.col}${x.r} ${x.day} ${x.label}`.replace(/[\s,]/g,'').toLowerCase().includes(q)
      })
      list.replaceChildren()
      if(!filtered.length){
        list.textContent=mode.value==='free'&&!remaining?'빈 입력 칸이 없습니다. 원본에서 입력 범위와 합계 수식을 확인하세요.':'조건에 맞는 항목이 없습니다.'
        return
      }
      let start=0
      const more=()=>{
        const batch=filtered.slice(start,start+80)
        list.querySelector('#sr-more')?.remove()
        list.insertAdjacentHTML('beforeend',batch.map((x,i)=>`<button type="button" data-entry="${start+i}" data-line="${x.r}"><b>${role==='outline'?esc(x.col)+x.r:x.r+'행'}</b><span>${x.day?esc(x.day)+' · ':''}${esc(x.label||'직접 입력')}</span><small>${readOnly?'보기':checklist?(x.complete?'완료':'미완료'):x.partial?'입력 중':x.complete?'보기':esc(x.col)+x.r}</small></button>`).join(''))
        start+=batch.length
        if(start<filtered.length)list.insertAdjacentHTML('beforeend',`<button id="sr-more" type="button">다음 항목 보기 · ${filtered.length-start}행 남음</button>`)
      }
      list.onclick=e=>{
        const btn=e.target.closest('button')
        if(btn?.id==='sr-more')more()
        else if(btn)jump(filtered[+btn.dataset.entry])
      }
      more()
      list.scrollTop=0
    }
    if(dated)$('sr-day').onchange=render
    search.oninput=mode.onchange=render
    render()
    if(!readOnly)self.EntryGuide?.mount(this,group,panel)
  }
  configure(){
    const v=this.view,{sheet,legacy}=v.p,existing=this.ranges[sheet]||[]
    const panel=this.panel('입력 범위 관리',`<p>${esc(sheet)}에서 반복 입력할 열의 첫 칸과 끝 칸을 지정하세요. 수식은 제외되고 설정은 이 브라우저에만 저장됩니다.</p>
      <form id="sr-form">
      <label>항목 이름<input required id="sr-title" maxlength="28" placeholder="예) 사용 금액"></label>
      <label>기준 열의 범위<input required id="sr-range" maxlength="22" placeholder="예) G20:G115" autocomplete="off"></label>
      <button type="submit">범위 추가</button></form>
      <p role="alert" id="sr-error"></p>
      ${existing.map((x,i)=>`<div class="sr-saved"><span>${esc(x.title)} · ${esc(x.range)}</span><button data-remove="${i}" type="button">설정 삭제</button></div>`).join('')}`)
    const save=async items=>{
      const data={...this.ranges,[sheet]:items}
      try{
        await SheetStore.commit([[this.key,{flow:true,ranges:data}]])
        this.ranges=Object.assign(Object.create(null),data)
        panel.close()
        await v.g.recalc()
      }catch{$('sr-error').textContent='설정을 저장할 수 없습니다. 브라우저 저장 공간을 확인하세요.'}
    }
    panel.querySelectorAll('[data-remove]').forEach(btn=>btn.onclick=()=>save(existing.filter((_,i)=>i!==+btn.dataset.remove)))
    $('sr-form').onsubmit=e=>{
      e.preventDefault()
      const title=$('sr-title').value.trim(),range=$('sr-range').value.replace(/[\s$]/g,'').toUpperCase()
      const [a,b,...rest]=range.split(':'),first=v.coord(a),last=v.coord(b)
      const msg=$('sr-error')
      if(!title||!first||!last||rest.length||first.c!==last.c||last.r<first.r||last.r-first.r>=10000)
        return msg.textContent='한 열 안에서 위에서 아래로 최대 10,000행까지 지정하세요.'
      if(existing.length>=20||existing.some(x=>x.range===range))return msg.textContent='같은 범위가 있거나 시트당 20개에 도달했습니다.'
      if(legacy&&last.r>=v.p.rowCount)return msg.textContent='XLS에서는 원본에 있는 셀만 지정하세요.'
      save([...existing,{title,range}])
    }
  }
}
