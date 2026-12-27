// The compact guide sits above the daily checklist. Opening it never changes a file.
const StartGuide=(()=>{
  const pref='workspace.startGuideOpen'
  let expanded=false,revision=0,busy=false,feedback='',timer,context
  const choices=new Map(),rendered=new WeakMap()
  try{expanded=localStorage.getItem(pref)==='1'}catch{}
  const supported=()=>typeof window.showDirectoryPicker==='function'
  const site=()=>group>0?group:2
  const key=()=>site()+':'+selected.slice(0,7)
  const live=r=>r.handle&&!r.missing&&r.checked&&!r.error
  const folderState=()=>ExcelFolder.state()
  const books=(k,ym=selected.slice(0,7),g=site())=>[...ExcelLinks.rows.values()].filter(r=>
    r.k===k&&r.g===g&&r.handle&&!r.missing&&NextBooks.belongs(r,ym))
  function chosen(list=books('ledger'),g=site()){
    const row=list.length===1?list[0]:list.find(r=>r.id===choices.get(g+':'+selected.slice(0,7)))
    return row&&live(row)?row:null
  }
  function view(){
    const next=key()+':'+selected
    if(next!==context){feedback='';context=next}
    return `<div class="sg-header"><details id="start-guide" ontoggle="StartGuide.toggle(this)" ${expanded?'open':''}>
      <summary><strong>처음 사용 길잡이</strong><span id="sg-brief">폴더 연결부터 하루 마감까지</span></summary>
      <div id="sg-steps"></div>
    </details><button type="button" class="sg-close-day" onclick="DayClose.open()">하루 마감</button></div>`
  }
  function show(){
    expanded=true
    page(0)
    $('start-guide')?.scrollIntoView({block:'nearest'})
  }
  function toggle(panel){
    if(!panel.isConnected)return
    expanded=panel.open
    try{localStorage.setItem(pref,expanded?'1':'0')}catch{}
    paint()
  }
  function update(){
    if(viewVisible()&&!timer)timer=setTimeout(()=>{timer=null;paint()},100)
  }
  function viewVisible(){return !!$('start-guide')?.isConnected}
  const action=(name,call,kind='',disabled=false)=>`<button type="button" class="${kind}" onclick="${call}" ${disabled?'disabled':''}>${esc(name)}</button>`
  const step=(title,copy,buttons='')=>`<li><div><strong>${title}</strong><p>${copy}</p></div>${buttons?'<div class="sg-actions">'+buttons+'</div>':''}</li>`
  function folderInfo(s){
    if(!supported())return 'PC용 Chrome 또는 Edge에서 연결'
    if(s.initializing)return '이 PC의 연결 확인 중…'
    if(s.busy&&!ExcelLinks.indexing)return s.progress||'폴더를 읽는 중…'
    if(!s.name)return '엑셀 폴더 미연결 · 여기서 시작하세요'
    if(!s.permitted)return '엑셀 폴더 권한 필요'
    if(ExcelLinks.indexing)return '분류 중 · '+(ExcelLinks.notice||'파일 확인 중…')
    return '엑셀 폴더 연결됨 · '+(s.progress||s.name)
  }
  function connections(book,prefs={}){
    const ym=selected.slice(0,7),prev=month(selected,-1).slice(0,7)
    return ['report','monthly'].map(k=>{
      const inFolder=r=>r.rootName===book.rootName
      const list=books(k,ym,2).filter(inFolder)
      const id=prefs[k]
      const row=id?list.find(r=>r.id===id):list.length===1?list[0]:null
      const old=books(k,prev,2).filter(inFolder)
      const template=!id&&!list.length&&book.rootName&&old.length===1&&live(old[0])&&old[0].dir&&/\.xlsx$/i.test(old[0].name)&&old[0].flowMonths?.includes(prev)?old[0]:null
      const state=id==='off'?'연결 안 함':row?.error?'열기 제한':row?(live(row)?'연결됨':'분류 중'):
        ExcelLinks.indexing?'분류 중':id?'연결 파일 확인':list.length?'파일 선택 필요':'이달 파일 없음'
      return {k,title:k==='report'?'일일보고서':'월간 수입지출내역',row:row&&live(row)?row:null,template,state}
    })
  }
  const prefsFor=book=>SheetStore.get('flow:targets:'+book.id+':'+selected.slice(0,7)).then(v=>v?.prefs||{})
  async function paint(){
    const rev=++revision,box=$('sg-steps'),day=selected,g=site()
    if(!box||!viewVisible())return
    const s=folderState(),brief=folderInfo(s)
    $('sg-brief').textContent=brief
    if(!$('start-guide').open)return
    const ready=s.name&&s.permitted,locked=s.initializing||s.busy||busy
    const list=books('ledger'),book=s.name&&!s.permitted?null:chosen(list)
    const ym=day.slice(0,7),prev=month(day,-1).slice(0,7)
    const heading=esc(groups[g])+' · '+esc(day)
    const select=list.length>1?`<select aria-label="이달 경리일보 선택" onchange="StartGuide.choose(this.value)">
      <option value="">같은 달 장부가 여러 개입니다. 사용할 파일을 고르세요</option>
      ${list.map(r=>`<option value="${esc(r.id)}" ${r===book?'selected':''} ${!live(r)?'disabled':''}>${esc(r.path||r.name)}${r.error?' · 열기 제한':!r.checked?' · 분류 중':''}</option>`).join('')}</select>`:''
    const folder=!supported()?action('엑셀 자료 보기','page(6)'):!ready?
      action(s.name?'권한 다시 허용':'폴더 연결','StartGuide.folder()','primary',locked)+(s.name?action('폴더 변경','StartGuide.folder(true)','',locked):''):
      action('파일 보기','ExcelFolder.browse()','',locked)+action('새로고침','StartGuide.folder()','',locked||ExcelLinks.indexing)+
      action('폴더 변경','StartGuide.folder(true)','',locked)
    const folderText=!supported()?'원본 자동 저장은 회사 PC의 Chrome 또는 Edge에서 사용하세요. 휴대폰에서는 일정과 결재 단계를 확인할 수 있습니다.':
      ready?`<b>${esc(s.name)}</b> · ${esc(ExcelLinks.notice||s.progress||brief)}`+(ExcelLinks.indexing?' · 분류가 끝나면 연결 결과가 표시됩니다.':''):
      s.name?'이 PC에 기억된 폴더의 읽기·쓰기 권한을 허용하세요.':
      '회사 PC에서 업무 폴더 하나를 선택하고 읽기·쓰기를 허용하세요. 하위 폴더도 함께 연결됩니다.'
    const flow=book&&g===2
    let prefs={}
    if(flow)try{prefs=await prefsFor(book)}catch{prefs=null}
    if(rev!==revision||!box.isConnected)return
    const links=flow&&prefs?connections(book,prefs):[]
    const config=links.some(x=>!x.row&&!x.template&&x.state!=='분류 중')
    const problems=links.map(x=>`<span class="sg-link ${x.row?'':'sg-warn'}">${x.title} · ${x.state}</span>`).join('')+
      (config?'<span class="sg-note">경리일보 아래 ‘연관 문서’에서 연결 설정을 확인하세요. 파일이 없다면 업무 폴더에 넣고 새로고침하세요.</span>':'')
    const last=books('ledger',prev).some(live)
    const launch=book?action('경리일보 열기','StartGuide.launch()','primary',locked):
      ready&&(!list.length||list.some(r=>r.error))&&!ExcelLinks.indexing?
      (last?action(+prev.slice(5)+'월 마감 · 장부 준비',"PeriodDesk.open('"+prev+"')"):'')+action('장부 찾기','StartGuide.search()'):''
    const summary=book?'Excel에서 해당 파일을 먼저 닫으세요. 여기서 경리일보를 열고 ‘수입내역’ 또는 ‘지출내역’을 눌러 거래를 한 건씩 입력하세요.':
      ready?(ExcelLinks.indexing?'이달 장부를 찾고 있습니다.':list.some(r=>r.error)?'열기 제한이 있습니다. 파일 보기에서 원인을 확인하세요.':list.length?'아래 파일 경로를 확인하세요.':'이달 장부를 찾지 못했습니다. 파일 위치와 귀속월을 확인하세요.'):'폴더를 연결한 뒤 작성일과 사업장을 확인하세요.'
    const prep=links.filter(x=>x.template&&!ExcelLinks.indexing).map(x=>action(x.k==='monthly'?+ym.slice(5)+'월 장부 만들기':+ym.slice(5)+'월 보고서 만들기',`StartGuide.create('${x.k}')`,'',locked)).join('')
    const linked=links.filter(x=>x.row).map(x=>action(x.k==='report'?'보고서 열기':'월간 내역 열기',`StartGuide.launch('${x.k}')`,'',locked)).join('')
    const verification='작성 창 하단의 ‘PC 저장 완료’를 확인하세요. '+(g===2?'‘연관 문서’에서 금액을 확인하고, 일일보고서를 직접 전송한 뒤 루틴을 체크하세요.':'월 시트에 전월 거래가 남아 있다면 먼저 ‘전월 복사 내역 확인’을 누르세요. 하루 마감에서 해당 날짜의 입출금과 잔액을 확인하세요.')
    const content='<ol>'+step('업무 폴더 연결',folderText+
      (s.warning?'<span class="sg-note sg-warn">'+esc(s.warning)+'</span>':'')+
      (feedback?'<span class="sg-note" role="status">'+esc(feedback)+'</span>':''),folder)+
      step(heading+' 경리일보',summary+select+problems+(prep?'<span class="sg-note">입력 전, 지난달 양식으로 이번 달 파일을 만들 수 있습니다.</span>':'')+
       (group<=0?'<span class="sg-note">상단에서 사업장을 고르면 해당 장부로 바뀝니다.</span>':''),launch+prep)+
      step('저장과 전송 확인',verification+'<span id="sg-status" role="status"></span>',linked)+
      step('결재와 하루 마감','실제로 결재가 끝난 단계까지만 기록하세요. ‘하루 마감’에서 세 사업장의 미처리 업무, 장부와 연관 문서를 함께 확인하세요.',
        action('결재 보기','openApprovalQueue()')+action('하루 마감 점검','DayClose.open()'))+
      '</ol>'+(ready?`<div class="sg-month">월말에만 사용 ${action(+ym.slice(5)+'월 마감',"PeriodDesk.open('"+ym+"')")}</div>`:'')
    if(rendered.get(box)!==content){
      box.innerHTML=content
      rendered.set(box,content)
    }
    if(!flow)return
    const note=$('sg-status')
    try{
      const status=await SheetStore.get('flow:status:'+book.id+':'+day)
      if(rev!==revision||!note.isConnected||!status)return
      if(status.hash!==book.hash){note.textContent='이후 장부가 변경되었습니다. ‘하루 마감’에서 해당 날짜의 금액을 다시 대조하세요.';return}
      if(status.pending){note.textContent='반영이 끝나지 않았습니다. 경리일보에서 처리 상태를 확인하세요.';return}
      const result=links.map(({k,title,row})=>{
        const item=status.results?.[k]
        return title+' '+(item?.issues?.length||!row||item?.id!==row.id?'확인 필요':item.message||'반영 기록 없음')
      })
      note.textContent='마지막 저장 · '+result.join(' · ')+(status.issues?.length?' · 원본 확인 필요':'')
    }catch{if(note.isConnected)note.textContent='경리일보의 연관 문서에서 결과를 확인하세요.'}
  }
  async function folder(change=false){
    const s=folderState()
    if(busy||s.busy||s.initializing)return
    busy=true;feedback='';update()
    try{
      const ok=await (change||!s.name?ExcelFolder.open():ExcelFolder.refresh())
      if(!ok)feedback=change||!s.name?'폴더 선택을 완료하지 않았습니다. 다시 선택할 수 있습니다.':'권한을 허용한 뒤 다시 시도하세요.'
    }catch{feedback='폴더를 열 수 없습니다. 경로와 읽기·쓰기 권한을 확인하세요.'}
    finally{busy=false;paint()}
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
  async function create(kind){
    const book=chosen(),day=selected
    if(!book||busy||ExcelLinks.indexing)return
    busy=true;feedback='';update()
    try{
      const {template:src,title}=connections(book,await prefsFor(book)).find(x=>x.k===kind)||{}
      if(!src||day!==selected||book!==chosen())return
      if(!confirm(src.path+'\n지난달 파일은 그대로 두고 '+day.slice(0,7)+' '+title+' 파일을 새로 만들까요? 이전 거래는 비웁니다.'))return
      await ExcelLinks.newPeriod(src,day)
      feedback=title+' 파일을 만들었습니다. 이미 입력한 내역은 경리일보의 ‘연관 문서’에서 다시 반영하세요.'
      ExcelLinks.refresh()
    }catch(e){feedback=e.name==='Error'?e.message:'파일을 만들지 못했습니다. 폴더 권한과 기존 파일을 확인하세요.'}
    finally{busy=false;paint()}
  }
  async function launch(kind){
    const book=chosen(),day=selected
    if(!book||busy)return paint()
    if(!kind)return ExcelLinks.launch(book.id,true,false,day)
    try{
      const r=connections(book,await prefsFor(book)).find(x=>x.k===kind)?.row
      if(r&&selected===day&&chosen()===book)return ExcelLinks.launch(r.id,true,false,day)
    }catch{feedback='연결 장부를 확인할 수 없습니다. 폴더를 새로고침하세요.'}
    paint()
  }
  return {view,toggle,choose,folder,search,launch,create,update,chosen,show}
})()
