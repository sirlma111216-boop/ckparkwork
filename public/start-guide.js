// This guide only reads the current device's links and last save status.
// Every action opens an existing workspace screen. Expanding it never edits a file.
const StartGuide=(()=>{
  const pref='workspace.startGuideOpen'
  let expanded=false,observer,revision=0
  const choices=new Map(),rendered=new WeakMap()
  try{expanded=localStorage.getItem(pref)==='1'}catch{}
  const site=()=>group>0?group:2
  const key=()=>site()+':'+selected.slice(0,7)
  const live=r=>r.handle&&!r.missing&&r.checked&&!r.error
  function candidates(k,ym=selected.slice(0,7),g=site()){
    return [...ExcelLinks.rows.values()].filter(r=>r.k===k&&r.g===g&&live(r)&&NextBooks.belongs(r,ym))
  }
  const findBook=list=>list.length===1?list[0]:list.find(r=>r.id===choices.get(key()))
  function target(book,kind){
    const list=candidates(kind).filter(r=>r.rootName===book.rootName)
    return list.length===1?list[0]:null
  }
  function view(){
    observer?.disconnect()
    return `<details id="start-guide" ontoggle="StartGuide.toggle(this)" ${expanded?'open':''}>
      <summary><strong>처음 사용 길잡이</strong><span>폴더 연결부터 마감까지</span></summary>
      <div id="sg-steps" aria-live="polite"></div>
    </details>`
  }
  function toggle(panel){
    if(!panel.isConnected)return
    expanded=panel.open
    try{localStorage.setItem(pref,expanded?'1':'0')}catch{}
    observer?.disconnect()
    if(!expanded)return
    observer=new MutationObserver(()=>{
      // The local index replaces the neighboring linked-books panel after a
      // rescan or after the user closes an editor.
      if(panel.isConnected&&panel.open)paint()
    })
    observer.observe(panel.parentElement,{childList:true})
    paint()
  }
  const action=(name,call,kind='')=>`<button type="button" class="${kind}" onclick="${call}">${esc(name)}</button>`
  const step=(title,copy,buttons='')=>`<li><div><strong>${title}</strong><p>${copy}</p></div>${buttons?'<div class="sg-actions">'+buttons+'</div>':''}</li>`
  async function paint(){
    const rev=++revision,box=$('sg-steps'),day=selected,g=site()
    if(!box||!$('start-guide').open)return
    const list=candidates('ledger'),book=findBook(list)
    const hasFolder=[...ExcelLinks.rows.values()].some(r=>r.rootName&&r.handle&&!r.missing)
    const connected=typeof window.showDirectoryPicker==='function'
    const ym=day.slice(0,7),prev=month(day,-1).slice(0,7)
    const heading=esc(groups[g])+' · '+esc(day)
    const select=list.length>1?`<select aria-label="이달 경리일보 선택" onchange="StartGuide.choose(this.value)">
      <option value="">연결할 장부를 선택하세요</option>
      ${list.map(r=>`<option value="${esc(r.id)}" ${r===book?'selected':''}>${esc(r.path||r.name)}</option>`).join('')}</select>`:''
    const folder=action(hasFolder?'폴더 확인':connected?'폴더 연결':'엑셀 자료 보기','StartGuide.folder()')
    const prepare=candidates('ledger',prev).length?action(+prev.slice(5)+'월 마감 · 장부 준비',"PeriodDesk.open('"+prev+"')"):''
    const launch=book?action('경리일보 열기','StartGuide.launch()','primary'):!list.length&&hasFolder?
      prepare||action('장부 찾기','StartGuide.search()'):''
    const summary=book?'엑셀에서 파일을 닫고, 해당 날짜의 수입내역과 지출내역을 열어 한 줄씩 입력하세요. 합계 칸을 누르면 입력 위치를 안내합니다.':
      list.length?'같은 달 장부가 여러 개입니다. 파일 경로를 확인하세요.':
      hasFolder?'아직 이달 장부를 찾지 못했습니다. 폴더 확인이 끝나면 등록된 자료를 확인하세요.':'폴더를 연결한 뒤 작은 달력에서 작성할 날짜를 고르세요.'
    const folderText=hasFolder?'이 PC에 등록한 자료를 사용합니다. 새 파일은 폴더 새로고침으로 확인하세요.':
      connected?'회사 PC에서 업무 폴더 하나를 선택하고 읽기·쓰기를 허용하세요. 하위 폴더도 함께 연결됩니다.':
      '원본 자동 저장은 회사 PC의 Chrome 또는 Edge에서 사용하세요. 휴대폰에서도 일정과 결재 단계를 확인할 수 있습니다.'
    const verification=g===2?'입력 후 ‘PC 저장 완료’를 확인하고 아래쪽 ‘연관 문서’에서 일일보고서와 수입지출내역의 반영 결과를 보세요.':
      '입력 후 ‘PC 저장 완료’를 확인하세요. 월마감에서 이월 잔액과 수입·지출을 대조할 수 있습니다.'
    const linked=book&&g===2?[['report','보고서 열기'],['monthly','월간 내역 열기']].map(([kind,title])=>
      target(book,kind)?action(title,"StartGuide.launch('"+kind+"')"):'').join(''):''
    const content='<ol>'+step('업무 폴더 연결',folderText,folder)+
      step(heading+' 경리일보',summary+select,launch)+
      step('자동 저장 확인',verification+'<span id="sg-status"></span>',linked)+
      step('결재와 마감','과장·이사장 결재 후 처리와 증빙 정리를 마치면 완료하세요. 마감에서 빠진 내역을 확인하세요.',
        action('결재 보기','page(3)')+(hasFolder||book?action(+ym.slice(5)+'월 마감',"PeriodDesk.open('"+ym+"')"):''))
      +'</ol>'
    if(rendered.get(box)!==content){
      box.innerHTML=content
      rendered.set(box,content)
    }
    if(!book||g!==2)return
    const note=$('sg-status')
    try{
      const status=await SheetStore.get('flow:status:'+book.id+':'+day)
      if(rev!==revision||!note.isConnected||!status)return
      if(status.hash!==book.hash){note.textContent='이후 장부가 변경되었습니다. 반영 상태를 다시 확인하세요.';return}
      if(status.pending){note.textContent='반영이 끝나지 않았습니다. 경리일보에서 처리 상태를 확인하세요.';return}
      const result=Object.entries({report:'일일보고서',monthly:'수입지출내역'}).map(([k,title])=>{
        const item=status.results?.[k]
        return title+' '+(item?.issues?.length?'확인 필요':item?.message||'반영 기록 없음')
      })
      note.textContent='마지막 저장 · '+result.join(' · ')+(status.issues?.length?' · 원본 확인 필요':'')
    }catch{if(note.isConnected)note.textContent='경리일보의 연관 문서에서 결과를 확인하세요.'}
  }
  function folder(){
    page(6)
    $('xf-panel')?.scrollIntoView({block:'center'})
    if(!$('xf-browse'))$('xf-open')?.click()
  }
  function search(){
    page(6)
    const box=$('lk-query')
    if(box){box.value=groups[site()]+' 경리일보';ExcelLinks.search(box.value);box.focus()}
    else $('xf-panel')?.scrollIntoView({block:'center'})
  }
  function choose(id){
    choices.set(key(),id)
    paint()
  }
  function launch(kind){
    const book=findBook(candidates('ledger'))
    const r=kind&&book?target(book,kind):book
    if(r)ExcelLinks.launch(r.id,true,false,selected)
    else paint()
  }
  return {view,toggle,choose,folder,search,launch}
})()
