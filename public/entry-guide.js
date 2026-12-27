// Stage an entire transaction through SheetView, never write a file here.
// Only the hospital driver's verified detail rows are eligible for quick entry.
;(()=>{
  'use strict'
  const trim=v=>String(v??'').trim()
  const clean=v=>trim(v).replace(/\s/g,'')
  const kinds=['병원비 계좌수입','병원비 현금수입','카드수입','간병비','외래정산','중간정산','퇴원정산','중도금','건강보험','의료급여','산재진료비','산재외래']
  const money=v=>{
    const s=trim(v).replace(/\s*원$/,'')
    if(!/^(?:\d{1,15}|\d{1,3}(?:,\d{3}){1,4})$/.test(s))return 0
    return Number(s.replaceAll(',',''))
  }
  function inspect(v,group){
    const {input,model}=v.g,{role,items}=group
    const isIncome=role==='income',cols=isIncome?'ABDGH':'ABDEGHJ'
    if(input.code!=='ledger'||input.g!==2||!['income','expense'].includes(role)||
      group.inferred||group.readOnly||v.readonly||v.p.preview||v.p.protected||v.p.damaged||
      model.historic||model.generic||model.sheet!==v.p.sheet||group.keys.join('')!=='G'||
      group.inputs.join('')!==cols)return
    const fund=model.sections.find(s=>s.title==='계정별 자금 현황')
    const detail=model.rowGroups?.find(g=>g.role===role&&g.keys.join('')==='G'&&g.inputs.join('')===cols)
    if(!fund||!detail?.rows.length)return
    const value=a=>v.field(a).value
    const accounts=[],counts=new Map()
    for(const [name,,inc,exp] of fund.rows){
      if(!inc?.addr||!exp?.addr)continue
      const tag=clean(name).split('(')[0],r=inc.addr.slice(1)
      if(!tag||/예금계|가용현금|총계|합계/.test(tag))continue
      counts.set(tag,(counts.get(tag)||0)+1)
      if(clean(value('A'+r))!==clean(name))continue
      accounts.push({tag,label:trim(name),addr:isIncome?inc.addr:exp.addr})
    }
    const unique=accounts.filter(a=>counts.get(a.tag)===1)
    // Never overwrite a filled caption, a merged follower, a protected or
    // formula cell, or a manually entered value outside the usual columns.
    const generic=items.find(x=>{
      if(!x.blank||x.partial||x.complete||x.day||!detail.rows.includes(x.r))return false
      const r=x.r
      for(const c of 'ABCDEFGHIJ'){
        const a=c+r
        if(trim(value(a))||v.p.cells[a]?.f||v.p.cells[a]?.lock)return false
        if(!cols.includes(c))continue
        const cell=v.field(a)
        if(cell.locked||cell.type!==(c==='G'?'number':'text'))return false
        const col=c.charCodeAt(0)-65
        if(v.p.merges.some(({s,e})=>s.r<=r-1&&e.r>=r-1&&s.c<=col&&e.c>=col&&(s.r!==r-1||s.c!==col||e.r!==s.r)))return false
      }
      return true
    })
    const reason=value('D3')!==input.day?'작성일과 원본의 날짜가 다릅니다. 작성일을 먼저 확인하세요.':
      !unique.length?'자금현황에서 구분할 수 있는 계좌를 찾지 못했습니다.':
      !generic?'합계 범위 안에 완전히 빈 행이 없습니다. 원본 행 목록에서 기존 항목을 확인하세요.':''
    return {accounts:unique,isIncome,r:generic?.r,rows:detail.rows,reason}
  }
  function plan(v,group,data,expected){
    const info=inspect(v,group)
    if(!info||info.reason||info.r!==expected)throw Error(info?.reason||'입력할 행이 바뀌었습니다. 닫고 다시 선택하세요.')
    const {isIncome,r,accounts,rows}=info
    const account=accounts.find(a=>a.tag===data.account)
    if(!account)throw Error('원본 자금현황에서 거래한 계좌를 선택하세요.')
    const amount=money(data.amount)
    if(!amount)throw Error('금액은 1원 이상으로 입력하세요. 예) 41,500')
    const kind=trim(data.kind),category=trim(data.category),detail=trim(data.detail),payee=trim(data.payee)
    if(isIncome&&!kinds.includes(kind))throw Error('수입 내역을 선택하세요.')
    if(!isIncome&&(!category||!payee||!detail))throw Error('계정과목, 업체명, 지출 내역을 입력하세요.')
    if(!isIncome&&/^(소계|합계|총계|예금대체|계좌간(?:이체|대체)|계좌대체)$/.test(clean(category)))
      throw Error('계좌 간 이동은 예금대체 항목에 입력하세요.')
    const values=isIncome?{A:account.tag,B:kind,D:detail,G:amount,H:trim(data.note)}:
      {A:account.tag,B:category,D:payee,E:detail,G:amount,H:trim(data.bank),J:trim(data.note)}
    const duplicate=rows.find(i=>{
      const at=c=>clean(v.field(c+i).value)
      return money(at('G'))===amount&&(!at('A')||at('A').split('(')[0]===account.tag)&&
        [...(isIncome?'BD':'BDE')].every(c=>at(c)===clean(values[c]))
    })
    const changes=Object.entries(values).filter(([,val])=>val!=='').map(([col,val])=>v.parse(col+r,String(val)))
    return {r,changes,duplicate}
  }
  function mount(owner,group,panel){
    const v=owner.view,info=inspect(v,group)
    if(!info)return
    const {accounts,isIncome,r,reason}=info,action=isIncome?'수입':'지출',day=v.g.input.day
    const option=(val,name=val)=>`<option value="${esc(val)}">${esc(name)}</option>`
    const field=(name,label,placeholder,required=false)=>`<label>${label}<input id="eg-${name}" maxlength="160" placeholder="${placeholder}" ${required?'required':''}></label>`
    const original=$('sr-original')
    original.insertAdjacentHTML('beforebegin',`<div class="eg-switch">
      <button type="button" id="eg-mode" aria-pressed="true">한 건 입력</button>
      <button type="button" id="eg-list" aria-pressed="false">원본 행 목록</button></div>
      <div id="eg-body">${reason?`<p>${esc(reason)}</p>`:`
      <form id="eg-form" autocomplete="off">
        <p class="eg-day">${esc(day)} · 병원 경리일보 <strong>${action} 1건</strong></p>
        <div class="eg-fields">
          <label>${isIncome?'입금':'출금'} 계좌<select id="eg-account" required>
            <option value="">자금현황에서 선택</option>${accounts.map(a=>option(a.tag,a.label)).join('')}</select></label>
          ${isIncome?`<label>수입 내역<select id="eg-kind" required><option value="">종류 선택</option>${kinds.map(k=>option(k)).join('')}</select></label>`:
            field('category','계정과목','예) 소모품비',true)+field('payee','업체명','예) 문구점',true)}
          <label>금액 (원)<input id="eg-amount" inputmode="numeric" maxlength="21" placeholder="${isIncome?'예) 41,500':'예) 3,200'}" required></label>
          ${field('detail',isIncome?'세부 내역 (선택)':'지출 내역',isIncome?'예) 외래 진료비':'예) 복사용지 구입',!isIncome)}
        </div>
        <details><summary>${isIncome?'비고':'계좌번호 · 비고'} (선택)</summary>
          <div class="eg-fields">${isIncome?'':field('bank','계좌번호','받는 분의 계좌번호') }${field('note','비고','추가 메모')}</div>
        </details>
        <p class="eg-preview" id="eg-preview"></p>
        <small>${v.g.flow?'PC 저장 완료 후 연관 문서에서 일일보고서와 월간 수입지출내역 반영 결과를 확인하세요.':'추가 후 작성 화면에서 저장 상태를 확인하세요.'}</small>
        <p role="alert" id="eg-error" hidden></p>
        <label id="eg-duplicate" hidden><input type="checkbox" id="eg-confirm">서로 다른 거래임을 확인했습니다.</label>
        <div class="eg-actions"><button type="button" id="eg-cancel">취소</button><button type="submit" id="eg-submit">${action} 추가</button></div>
      </form>`}</div>`)
    const toggle=easy=>{
      original.hidden=easy
      $('eg-body').hidden=!easy
      $('eg-mode').setAttribute('aria-pressed',String(easy))
      $('eg-list').setAttribute('aria-pressed',String(!easy))
      panel.scrollTop=0
    }
    $('eg-mode').onclick=()=>toggle(true)
    $('eg-list').onclick=()=>toggle(false)
    toggle(true)
    if(reason)return
    const form=$('eg-form'),alert=$('eg-error'),confirm=$('eg-confirm')
    const preview=()=>{
      const amount=money($('eg-amount').value)
      const account=accounts.find(a=>a.tag===$('eg-account').value)
      const fields=isIncome?`수입 내역 B${r} · 세부 D${r}`:`계정과목 B${r} · 업체 D${r} · 내역 E${r}`
      $('eg-preview').textContent=`원본 ${r}행 · 계좌 A${r} · ${fields} · 금액 G${r}`+
        (amount?' ('+amount.toLocaleString('ko-KR')+'원)':'')+(account?' · 자금현황 '+account.addr+' 확인':'')
    }
    preview()
    form.oninput=e=>{
      if(e.target===confirm)return
      confirm.checked=false
      $('eg-duplicate').hidden=alert.hidden=true
      preview()
    }
    $('eg-amount').onblur=e=>{
      const n=money(e.target.value)
      if(n)e.target.value=n.toLocaleString('ko-KR')
    }
    $('eg-cancel').onclick=()=>panel.close()
    $('eg-account').focus({preventScroll:true})
    let submitted=false
    form.onsubmit=e=>{
      e.preventDefault()
      if(submitted||!panel.open)return
      try{
        if(v.g.working||v.g.needsRefresh||v.g.model.paper!==v.p)throw Error('원본을 다시 계산하는 중입니다. 잠시 뒤 다시 시도하세요.')
        const data=Object.fromEntries(['account','kind','category','payee','detail','amount','note','bank'].map(k=>[k,$('eg-'+k)?.value]))
        const result=plan(v,group,data,r)
        if(result.duplicate&&!confirm.checked){
          $('eg-duplicate').hidden=false
          throw Error(`${result.duplicate}행에 같은 내역과 금액이 있습니다. 추가할 거래인지 확인하세요.`)
        }
        submitted=true
        $('eg-submit').disabled=true
        v.record(result.changes)
        panel.close()
        owner.shown.add(r)
        v.layout()
        v.go('G'+r)
      }catch(err){alert.textContent=err.message;alert.hidden=false}
    }
  }
  self.EntryGuide={inspect,plan,mount}
})()
