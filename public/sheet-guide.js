// Explain the selected field using the projected workbook. Nothing from the
// sheet or the help text is sent to the scheduler.
const SheetGuide=(()=>{
  const text=v=>String(v??'').replace(/\s+/g,' ').trim()
  const concise=v=>text(v).slice(0,45)
  const dates=/^\d{4}-\d\d-\d\d$/
  function refs(formula){
    // Do not turn a range in another workbook or a quoted string into a local link.
    const f=String(formula||'').replace(/"(?:[^"]|"")*"/g,' ').replaceAll('$','')
    if(/[\[\]]|INDIRECT\s*\(|OFFSET\s*\(/i.test(f))return []
    const out=[]
    for(const x of f.matchAll(/(?:^|[^a-z0-9_.!])(?:(?:'((?:[^']|'')+)'|([\w가-힣.]+))!)?([A-Z]{1,3}[1-9]\d{0,6})(?::([A-Z]{1,3}[1-9]\d{0,6}))?(?![\w.(])/gi)){
      const addr=x[3].toUpperCase(),end=x[4]?.toUpperCase(),tab=(x[1]||x[2]||'').replaceAll("''","'")
      const label=(tab?tab+'!':'')+addr+(end?':'+end:'')
      if(!out.some(item=>item.label===label))out.push({addr,end,tab,label})
      if(out.length===8)break
    }
    return out
  }
  // Use short, recognizable headers, never an arbitrary name or a transaction
  // narrative from the row above a formula.
  function heading(p,a){
    const col=a.replace(/\d+$/,''),row=+a.slice(col.length)
    const known=/^(?:전일잔액|금일잔액|잔액|수입|지출|입금액|출금액|금액|합계|총계|소계|수량|단가|공급가액|세액|부가세|부가가치세|과세금액|청구금액|관리비|사용량|전기료|수도료|이용금액|실수령액|지급총액|실지급액|공제합계|공제액|기본급|근무일수|근무시간|일수|시간|인원|합산금액|정산금액|간병비|국민연금|건강보험료|소득세|지방소득세)$/
    for(let n=row-1;n>0&&n>=row-24;n--){
      const t=text(p.cells[col+n]?.v).replace(/\s/g,'')
      if(known.test(t))return t
    }
    return ''
  }
  // Match the account keys used by FormDrivers.ledger.accounts. A blank
  // A-cell belongs to a previous line only inside a real monthly merge.
  function assess(v){
    const {g,p}=v,m=g.model,{code,g:site}=g.input,hospital=site===2
    if(code!=='ledger'||![1,2,3].includes(site)||v.readonly||p.preview||m.staleMonth||p.sheet!==m.sheet)return []
    const funds=m.sections.find(s=>s.title==='계정별 자금 현황')
    if(!funds)return []
    const rows=role=>m.rowGroups?.find(h=>h.role===role)?.rows||[]
    const clean=s=>String(s??'').replace(/\s+/g,'')
    const key=s=>hospital?clean(s).split('(')[0]:clean(s).replace(/새마을금고/g,'새마을').replace(/은행|[()]/g,'')
    const accounts=new Map(),anchors=new Map()
    let first,changedLabels=false
    for(const [label,opening,income,expense] of funds.rows){
      if(!income?.addr||!expense?.addr||!opening?.addr)continue
      const a='A'+opening.addr.slice(1),name=clean(label),tag=key(name)
      if(!tag||/합계|총계|예금계|가용현금/.test(tag))continue
      first||={income:income.addr,expense:expense.addr}
      if(v.change(a)||p.cells[a]?.f)changedLabels=true
      accounts.set(tag,accounts.has(tag)?null:{name,label,tag,income:income.addr,expense:expense.addr})
    }
    if(!first)return []
    if(!hospital&&[...accounts.values()].includes(null))
      return [{addr:first.income,title:'계좌명 중복',why:'자금 현황에 같은 이름의 계좌가 있어 자동 합산할 수 없습니다. 계좌 구분을 확인하세요.'}]
    if(!hospital)for(const {s,e} of p.merges||[]){
      if(s.c!==0||e.c>1||s.r===e.r||s.r<13)continue
      for(let i=s.r+1;i<=Math.min(e.r+1,350);i++)anchors.set(i,'A'+(s.r+1))
    }
    const options=[...accounts.values()].filter(Boolean).map(h=>({label:h.label,value:hospital?h.tag:h.name}))
    // Recalculation can change the upper amounts. Only use issues from the
    // current calculation, never infer an allocation from yesterday's totals.
    const issues=g.needsRefresh?[]:m.issues||[],direct=[],prior=[],checks=[]
    const manual=a=>v.change(a)?.source==='직접 입력'
    for(const [role,title] of [['income','수입'],['expense','지출']]){
      const side=issues.filter(s=>s.includes(title)&&/상단|계정 합계|계정별 합계|계정별 (수입|지출) 합계|기존 값이나 직접 입력/.test(s))
      const seen=new Set()
      for(const r of rows(role)){
        const a=anchors.get(r)||'A'+r,b=(hospital?'G':'S')+r
        if(!Number(v.field(b).value)||seen.has(a))continue
        const touched=manual(a)||manual(b)||!hospital&&manual('C'+r)
        if(!touched&&!side.length)continue
        const name=clean(v.field(a).value),account=accounts.get(key(name))
        if(account&&(!hospital||name===account.name||name===account.tag))continue
        seen.add(a)
        const merged=anchors.has(r)
        const why=merged?'여러 행이 공유하는 계좌입니다. 해당 구역을 먼저 확인하세요.':
          '금액은 명세에 포함되지만 자금 현황에서 빠질 수 있습니다.'
        ;(touched?direct:prior).push({addr:a,title:title+' '+r+'행 · 계좌 '+(name?'불일치':'미지정'),why,
          options:merged||changedLabels||v.field(a).locked?[]:options})
      }
      if(side.length){
        const manualCell=side.find(s=>/^[EFKO]\d+의 기존 값/.test(s))
        const addr=manualCell?.match(/^[EFKO]\d+/)[0]||first[role]
        const mismatch=side.find(s=>s.includes('합계가 다릅니다'))
        const transfer=side.find(s=>s.includes('예금대체'))
        // A reported missing bank above already points at the precise cell.
        if(mismatch||transfer||side.some(x=>!x.includes('계정을 확인하세요.')))
          checks.push({addr,title:'자금 현황 · '+title+(mismatch?' 합계 차이':' 확인'),why:manualCell||transfer||mismatch||side[0]})
      }
    }
    if(issues.some(s=>s.startsWith('계좌 간 이체 입금'))){
      const r=rows('moveIn')[0]||rows('moveOut')[0]
      if(r)checks.unshift({addr:'G'+r,title:'예금대체 금액 차이',why:'계좌 간 이체 입금과 출금 합계를 맞춰 주세요.'})
    }
    return [...direct,...prior,...checks]
  }
  function checkAccounts(v){
    const box=$('sh-account')
    if(!box)return
    const warnings=assess(v),first=warnings[0]
    v.accountFlags=new Set(warnings.map(w=>w.addr))
    box.hidden=!first
    if(!first){box.replaceChildren();return}
    const {addr,title,why,options=[]}=first
    const more=warnings.length>1?' 외 '+(warnings.length-1)+'건':''
    box.innerHTML=`<div><strong>${esc(title+more)}</strong> ${esc(why)}</div>
      <button type="button" data-go-account>${esc(addr)}로 이동</button>
      ${options.length?`<select aria-label="${esc(addr)} 계좌 선택"><option value="">계좌 선택</option>
        ${options.map(({label},i)=>`<option value="${i}">${esc(label)}</option>`).join('')}</select>
        <input data-account-text aria-label="${esc(addr)} 계좌 직접 입력" maxlength="160" placeholder="계좌 직접 입력">
        <button type="button" data-apply-account disabled>계좌 적용</button>`:''}`
    const valid=()=>!v.g.working&&v.commit()&&box.isConnected&&assess(v)[0]?.addr===addr
    box.querySelector('[data-go-account]').onclick=()=>{
      if(!valid())return
      v.go(addr)
    }
    if(!options.length)return
    const picker=box.querySelector('select'),apply=box.querySelector('[data-apply-account]')
    const custom=box.querySelector('[data-account-text]')
    picker.onchange=()=>{custom.value='';apply.disabled=picker.value===''}
    custom.oninput=()=>{picker.value='';apply.disabled=!custom.value.trim()}
    apply.onclick=()=>{
      if(!valid()||!apply.isConnected||picker.value===''&&!custom.value.trim())return
      try{
        const value=custom.value.trim()||options[Number(picker.value)].value
        const edit=v.parse(addr,value)
        v.go(addr)
        v.record([edit])
      }catch(e){v.info(e.message)}
    }
  }
  function explain(v,a){
    const {p,g}=v,input=g.input,item=p.cells[a]||{},c=v.field(a),meta=v.entries.get(g.key(c))
    const col=a.replace(/\d+$/,''),row=+a.slice(col.length),value=k=>text(p.cells[k]?.v)
    const groups=p.groups||[],buttons=[]
    const add=(label,action)=>{if(buttons.length<5&&!buttons.some(b=>b.label===label))buttons.push({label,action})}
    const jump=(label,addr)=>add(label,()=>v.go(addr))
    const btn=(label,id)=>{if($(id))add(label,()=>$(id)?.click())}
    const groupButton=group=>{
      const i=groups.indexOf(group)
      if(i>=0)add(group.title+' 열기',()=>$('sh-rows')?.querySelector(`[data-items="${i}"]`)?.click())
    }
    const byRole=k=>groups.find(h=>h.role===k)
    const group=groups.find(h=>h.inputs?.includes(col)&&h.items?.some(i=>i.r===row))
    const fixed=g.fixedDate(c)
    const ledger=input.code==='ledger',hospital=ledger&&input.g===2
    const site=ledger&&[1,3].includes(input.g)
    const colHeads=h=>concise(value(col+h))
    const s=g.model.sections.find(s=>s.rows.some(r=>r.some(x=>x?.addr===a&&x.sheet===p.sheet)))
    const slot=s?.rows.find(r=>r.some(x=>x?.addr===a&&x.sheet===p.sheet))
    const title=s?.columns[slot?.findIndex(x=>x?.addr===a&&x.sheet===p.sheet)]
    let label=title||group?.title||'',mode=c.locked?'조회 전용':'직접 입력',why=''
    const role=group?.role
    const refsOfCell=refs(item.f)
    const moneyCols=site?'GKOS':'DEFG'
    const cashRow=(hospital||site)&&moneyCols.includes(col)&&row>(site?6:4)&&row<(byRole('income')?.items[0]?.r||18)-2
    if(cashRow){
      const kind=['기초 잔액','수입','지출','마감 잔액'][moneyCols.indexOf(col)]
      if(kind)label=concise(value('A'+row))+' '+kind
    }
    if(role==='income'||role==='expense'){
      const name=site?{A:'계좌',C:'날짜',G:'항목',K:'내역',S:'금액',W:'비고'}:
        hospital?{A:'계좌 구분',B:role==='income'?'수입 내역':'계정과목',D:role==='income'?'세부 내역':'업체명',E:'지출 내역',G:'금액',H:role==='income'?'비고':'계좌번호',J:'비고'}:{}
      label=group.title+' · '+(name[col]||title||col+'열')
    }
    if(!label&&item.f){
      const near=['A','B','C'].map(k=>value(k+row)).find(x=>x.length<22&&/합계|소계|총계|잔액|총액|수입|지출|계$/.test(x.replace(/\s/g,'')))
      label=near||heading(p,a)||colHeads(row-1).match(/^(?:합계|지출|수입|총계|금액|잔액|부가세|공급가액)$/)?.[0]||'계산 결과'
    }
    if(p.damaged)why='이 시트의 일부 내용을 읽지 못해 저장을 막았습니다. 정상 사본을 연결하거나 Excel에서 복구한 사본을 확인해 주세요.'
    else if(p.pictures)why='그림으로 저장된 자료여서 셀에 입력할 수 없습니다. 표가 있는 원본 파일을 선택해 주세요.'
    else if(p.protected)why='Excel에서 보호된 시트입니다. 보호되지 않은 입력용 시트가 있는지 확인하세요.'
    else if(p.preview){
      why='이전 시트를 보고 있습니다. 해당 날짜를 선택해 작성하거나 작성 중인 시트로 돌아가세요.'
      btn('이 날짜 작성','sh-day');btn('작성으로 돌아가기','sh-return')
    }else if(fixed){
      mode='날짜 자동 설정';label='작성 기준일'
      why='선택한 작성일로 새 시트를 만듭니다. 날짜는 작성일·자료 화면에서 바꿀 수 있습니다.'
      btn('작성일 바꾸기','fs-back')
    }else if(item.f){
      mode='자동 계산'
      const list=refsOfCell
      const isTotal=groups.find(h=>h.items?.some(i=>i.r===row-1)&&h.keys?.includes(col)&&list.some(ref=>ref.end&&ref.end===col+(row-1)))
      if(isTotal)label=isTotal.title+' 합계'
      const op=/^SUM\s*\(/i.test(item.f)?'합계':/^AVERAGE\s*\(/i.test(item.f)?'평균':'계산 결과'
      const source=list.slice(0,4).map(x=>x.label).join(', ')+(list.length>4?' 등':'')
      why=source?`${source}의 ${op}입니다. 수식을 보호하므로 참조하는 칸에서 수정하세요.`:
        'Excel 수식으로 채워진 칸입니다. 위 fx 표시줄에서 계산 기준을 확인하세요.'
      if(cashRow&&col===moneyCols[3]&&list.length>=3&&[...moneyCols.slice(0,3)].every(k=>list.some(z=>z.addr===k+row))&&item.f.includes('-')&&item.f.includes('+'))
        why=`기초 잔액(${moneyCols[0]+row})에 수입을 더하고 지출을 뺀 값입니다. 입출금은 아래 명세에서 입력하세요.`
      for(const ref of list){
        if(ref.tab&&ref.tab!==p.name&&ref.tab!==p.sheet){
          if(p.visible.includes(ref.tab))add(ref.tab+' 시트 보기',()=>v.tab(ref.tab))
          continue
        }
        if(!v.coord(ref.addr))continue
        const n=+ref.addr.replace(/^\D+/,''),end=ref.end?+ref.end.replace(/^\D+/,''):n
        const inputGroup=groups.find(h=>ref.end&&end>n&&h.items?.some(x=>x.r>=n&&x.r<=end)&&h.inputs?.includes(ref.addr.replace(/\d+$/,'')))
        if(inputGroup)groupButton(inputGroup)
        else if(!cashRow||!byRole('income')){
          const hint=heading(p,ref.addr)
          jump((hint?hint+' ':'')+ref.label+' 보기',ref.addr)
        }
      }
      if(item.stale)why+=' 현재는 최근 저장값입니다. 정확한 값은 Excel에서 다시 계산하세요.'
    }else if(v.readonly)why='이 파일은 조회 상태입니다. 작성일과 연결한 양식을 확인하세요.'
    else if(c.locked){
      why=item.t==='e'?'수식 오류가 있는 칸입니다. 원본의 참조 범위를 확인하세요.':item.t==='b'?'참 또는 거짓으로 저장된 칸입니다. Excel에서 해당 체크 항목을 확인하세요.':
        p.legacy&&!p.cells[a]?'이전 형식의 엑셀은 기존에 저장된 입력 칸만 바꿀 수 있습니다. 기존 행을 선택하세요.':'원본의 고정 항목입니다. 옆의 입력 칸이나 해당 명세를 사용하세요.'
    }else if(cashRow&&[moneyCols[1],moneyCols[2]].includes(col)&&byRole('income')){
      mode='명세에서 반영'
      why='해당 계좌를 선택하고 내역과 금액을 먼저 입력하세요. 직접 금액을 입력했다면 명세와 맞는지 확인하세요.'
    }else if(role==='income'||role==='expense'){
      why=site?'거래 날짜와 계좌, 내역, 금액을 같은 행에 입력합니다.':
        hospital?role==='income'?'같은 행에 계좌 구분, 수입 내역과 금액을 입력하세요. 병원비와 간병비는 각각 한 행에 적습니다.':
        '계좌 구분, 과목, 업체명, 내역, 금액을 한 행에 적습니다.':'연결된 경리일보에서 자동 반영되는 금액은 먼저 원장을 확인하세요.'
      if(ledger&&col==='A')why+=' 위 자금 현황에 있는 계좌 구분을 적으세요. 계좌번호는 쓰지 않습니다.'
    }else if(meta?.reason&&meta.suggest!==undefined)why='추천 근거 · '+concise(meta.reason)+'입니다. 현재 값과 비교한 뒤 입력하세요.'
    else if(c.type==='date')why='연도, 월, 일을 2027-01-04처럼 입력하세요.'
    else if(c.type==='time')why='시간은 09:30처럼 입력하세요.'
    else if(c.type==='number')why='숫자를 입력하세요. 금액에는 원 기호를 붙이지 않습니다.'
    else why='이 칸에서 입력할 수 있습니다. Enter는 아래 칸, Tab은 오른쪽 칸으로 이동합니다.'
    if(p.entryTab)btn('입력표로 이동','sh-entry')
    if(!p.preview&&!p.damaged&&!p.pictures&&!p.protected){
      if(cashRow&&byRole('income')){groupButton(byRole('income'));groupButton(byRole('expense'))}
      if(group)groupButton(group)
      if((input.kind==='report'||input.kind==='monthly')&&input.g===2&&input.linkId){
        const d=p.day||input.day
        const here=ExcelLinks.rows.get(input.linkId)
        const options=[...ExcelLinks.rows.values()].filter(r=>r.handle&&!r.error&&!r.missing&&r.rootName===here?.rootName&&r.g===2&&r.k==='ledger'&&r.flowMonths?.includes(d.slice(0,7)))
        if(options.length===1&&dates.test(d))add('경리일보 열기 · '+d,async()=>{
          await FormStudio.close()
          if(!$('writer').open)await ExcelLinks.launch(options[0].id,true,false,d)
        })
      }
      if(c.locked&&!buttons.length)btn('작성일·자료 확인','fs-back')
    }
    if(!c.locked&&!v.readonly&&!p.pictures){
      add('이 칸에 입력',()=>{v.go(a);v.begin()})
    }
    return {mode,label:text(label),why,buttons}
  }
  function show(v,a){
    const box=$('sh-coach')
    if(!box||!a||!v.p)return
    const {mode,label,why,buttons}=explain(v,a)
    box.hidden=false
    box.dataset.cell=a
    box.innerHTML=`<div><b>${esc(a)} · ${esc(mode)}</b> <strong>${esc(label)}</strong><span>${esc(why)}</span></div>
      <div class="coach-actions">${buttons.map(({label},i)=>`<button type="button" data-help="${i}">${esc(label)}</button>`).join('')}<button type="button" aria-label="입력 안내 닫기" id="coach-close">닫기</button></div>`
    for(const el of box.querySelectorAll('[data-help]'))el.onclick=async()=>{
      if(v.g.working||!v.commit())return
      await buttons[Number(el.dataset.help)].action()
    }
    $('coach-close').onclick=()=>{box.hidden=true;v.win.focus({preventScroll:true})}
  }
  return {show,refs,explain,assess,checkAccounts}
})()
