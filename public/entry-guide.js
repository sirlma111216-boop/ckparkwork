// Stage an entire transaction through SheetView, never write a file here.
// Only the ledger driver's verified detail rows are eligible for quick entry.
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
  // A monthly account can span many lines. Keep its label unchanged and
  // never infer a shared account from a neighbouring unmerged row.
  const bank=v=>clean(v).replace(/새마을금고/g,'새마을').replace(/은행|[()]/g,'')
  function siteInfo(v,group){
    const {input,model}=v.g,{p}=v,{role,items}=group,isIncome=role==='income'
    const fail=reason=>({site:true,isIncome,accounts:[],reason})
    const date=input.day,tab=(model.copyTo||model.sheet).replace('.','-').replace(/-(\d)$/,'-0$1')
    if(model.staleMonth)return {...fail('전월 거래가 남아 있습니다. 먼저 전월 복사 내역을 확인한 뒤 새 거래를 추가하세요.'),review:true}
    if(input.siteConflict||!/^\d{4}-\d\d-\d\d$/.test(date)||!Number.isFinite(Date.parse(date))||
      new Date(date).toISOString().slice(0,10)!==date||tab!==date.slice(0,7))
      return fail('작성일과 사업장, 원본 시트의 대상 월이 일치하는지 확인하세요.')
    const value=a=>v.field(a).value
    const fund=model.sections.find(s=>s.title==='계정별 자금 현황')
    const detail=model.rowGroups?.find(g=>g.role===role&&g.keys.join('')==='S'&&g.inputs.join('')==='ACGKSW')
    const mismatch='계좌·날짜·계정·내역·금액 열을 확인할 수 없습니다. 원본 행 목록에서 해당 날짜와 합계 범위를 확인하세요.'
    if(!fund||!detail?.rows.length||group.keys.join('')!=='S'||group.inputs.join('')!=='ACGKSW')return fail(mismatch)
    const rows=detail.rows,head=rows[0]-1,limit=rows.at(-1)
    if(head<13||limit>350||clean(value('K6'))!=='수입'||clean(value('O6'))!=='지출'||
      !clean(value('G6')).includes('잔액')||[...'ACGKSW'].some((c,i)=>clean(value(c+head))!==['구분','날짜','계정','내역','금액','비고'][i]))return fail(mismatch)
    const accounts=[],seen=new Set(),anchors=new Map()
    for(const [name,,inc,exp] of fund.rows){
      if(!inc?.addr||!exp?.addr)continue
      const tag=bank(name),r=inc.addr.slice(1),addr=isIncome?inc.addr:exp.addr
      if(!tag||seen.has(tag)||bank(value('A'+r))!==tag||v.change('A'+r)||p.cells['A'+r]?.f)
        return fail('자금현황의 계좌명이 중복되거나 변경되었습니다. 원본 계좌 구분을 확인하세요.')
      seen.add(tag)
      if(!/^K\d+$/.test(inc.addr)||exp.addr!=='O'+r||v.field(addr).locked||p.hiddenRows.includes(Number(r)-1))continue
      accounts.push({tag,label:trim(name),addr})
    }
    for(const {s,e} of p.merges){
      if(s.c!==0||s.r===e.r||s.r>=limit||e.r<head)continue
      if(e.c>1||s.r<head||e.r>=limit)return fail(mismatch)
      for(let r=s.r+1;r<=e.r+1;r++)anchors.set(r,'A'+(s.r+1))
    }
    const anchor=r=>anchors.get(r)||'A'+r
    // Empty detail columns are required even for a named account. Do not
    // replace a caption, an undated prior entry, a formula or a shared label.
    const slots=[]
    for(const item of items){
      const {r}=item
      if(item.partial||item.complete||item.day||!rows.includes(r))continue
      const a=anchor(r),name=bank(value(a))
      if((!name&&(anchors.has(r)||v.field(a).locked))||p.cells[a]?.f||v.change(a)?.source==='직접 입력')continue
      if(name&&!seen.has(name))continue
      if(Array.from({length:33},(_,n)=>v.addrOf(r-1,n+1)).some(k=>trim(value(k))||p.cells[k]?.f||p.cells[k]?.lock||p.cells[k]?.note))continue
      if([...'CGKSW'].some(c=>{
        const f=v.field(c+r),col=c.charCodeAt(0)-65
        return f.locked||f.type!==(c==='C'?'date':c==='S'?'number':'text')||
          p.merges.some(({s,e})=>s.r<=r-1&&e.r>=r-1&&s.c<=col&&e.c>=col&&(s.r!==r-1||e.r!==s.r||s.c!==col))
      }))continue
      slots.push({r,a,name,hidden:p.hiddenRows.includes(r-1)})
    }
    for(const account of accounts){
      const matches=slots.filter(s=>s.name===account.tag||!s.name)
      const slot=matches.sort((a,b)=>Number(!a.name)-Number(!b.name)||Number(a.hidden)-Number(b.hidden)||a.r-b.r)[0]
      if(slot)Object.assign(account,slot)
    }
    const free=slots.filter(s=>!s.name).sort((a,b)=>Number(a.hidden)-Number(b.hidden)||a.r-b.r)[0]
    const block=model.fundLayout?.[role]
    const append=block&&block.total===block.last+1&&block.total<347&&{r:block.total,a:'A'+block.total,append:true}
    if(append)for(const a of accounts)if(!a.r)Object.assign(a,append)
    const r=accounts.find(a=>a.r)?.r||free?.r||append?.r
    const reason=!r?'선택할 수 있는 계좌에 빈 행이 없습니다. 원본 행 목록에서 기존 거래를 확인하세요. 새 행이 필요하면 Excel에서 해당 계좌의 합계 범위 안에 추가하세요.':''
    return {site:true,isIncome,r,accounts,rows,anchor,reason,free:free||append}
  }
  function resolve(info,data){
    const raw=trim(data.custom),key=info.site?bank(raw):clean(raw)
    const selected=info.accounts.find(a=>a.tag===data.account)
    if(!raw)return selected
    const match=info.accounts.find(a=>a.tag===key||clean(a.label)===clean(raw))
    if(match)return match
    if(!key||/^(소계|합계|총계|예금계|가용현금)$/.test(key))return
    if(info.site&&!info.free)return
    return {...info.free,tag:raw,custom:true}
  }
  function sitePlan(v,info,data,expected){
    if(info.reason)throw Error(info.reason)
    const account=resolve(info,data),r=account?.r
    if(!account)throw Error('계좌를 입력하세요. 독립된 빈 행이 없으면 실제 반영할 계좌를 목록에서 선택하세요.')
    if(!r||r!==expected)throw Error('선택한 계좌의 빈 행이 바뀌었습니다. 창을 닫고 다시 선택하세요.')
    const amount=money(data.amount),day=v.g.input.day,category=trim(data.category),detail=trim(data.detail)
    if(!amount)throw Error('금액은 1원 이상으로 입력하세요. 예) 41,500')
    if(!category||!detail)throw Error('계정과 내역을 입력하세요.')
    if(/^(소계|합계|총계|예금대체|계좌간(?:이체|대체)|계좌대체)$/.test(clean(category)))throw Error('합계나 계좌 간 대체는 새 수입·지출로 추가할 수 없습니다.')
    const duplicate=info.rows.find(i=>{
      const at=c=>clean(v.field(c+i).value)
      const other=bank(v.field(info.anchor(i)).value)
      return at('C')===day&&money(at('S'))===amount&&(!other||other===bank(account.tag))&&at('G')===clean(category)&&at('K')===clean(detail)
    })
    const values={C:day,G:category,K:detail,S:amount,W:trim(data.note)}
    if(!account.name)values.A=account.tag
    const changes=Object.entries(values).filter(([,val])=>val!=='').map(([c,val])=>account.append?
      {c:{addr:c+r,type:c==='S'?'number':c==='C'?'date':'text'},value:val}:v.parse(c+r,String(val)))
    return {r,changes,duplicate}
  }
  function inspect(v,group){
    const {input,model}=v.g,{role,items}=group
    const isIncome=role==='income',cols=isIncome?'ABDGH':'ABDEGHJ'
    if(input.code!=='ledger'||!['income','expense'].includes(role)||
      group.inferred||group.readOnly||v.readonly||v.p.preview||v.p.protected||v.p.damaged||
      model.historic||model.generic||model.sheet!==v.p.sheet)return
    if([1,3].includes(input.g))return siteInfo(v,group)
    if(input.g!==2||group.keys.join('')!=='G'||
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
      !generic?'합계 범위 안에 완전히 빈 행이 없습니다. 원본 행 목록에서 기존 항목을 확인하세요.':''
    return {accounts:unique,isIncome,r:generic?.r,rows:detail.rows,reason}
  }
  function plan(v,group,data,expected){
    const info=inspect(v,group)
    if(info?.site)return sitePlan(v,info,data,expected)
    if(!info||info.reason||info.r!==expected)throw Error(info?.reason||'입력할 행이 바뀌었습니다. 닫고 다시 선택하세요.')
    const {isIncome,r,accounts,rows}=info
    const account=resolve(info,data)
    if(!account)throw Error('거래한 계좌를 선택하거나 직접 입력하세요.')
    const amount=money(data.amount)
    if(!amount)throw Error('금액은 1원 이상으로 입력하세요. 예) 41,500')
    const kind=trim(data.customKind)||trim(data.kind),category=trim(data.category),detail=trim(data.detail),payee=trim(data.payee)
    if(isIncome&&!kind)throw Error('수입 내역을 선택하거나 직접 입력하세요.')
    if(!isIncome&&(!category||!payee||!detail))throw Error('계정과목, 업체명, 지출 내역을 입력하세요.')
    if(!isIncome&&/^(소계|합계|총계|예금대체|계좌간(?:이체|대체)|계좌대체)$/.test(clean(category)))
      throw Error('계좌 간 이동은 예금대체 항목에 입력하세요.')
    const name=account.label&&clean(account.label)===account.tag?account.label:account.tag
    const values=isIncome?{A:name,B:kind,D:detail,G:amount,H:trim(data.note)}:
      {A:name,B:category,D:payee,E:detail,G:amount,H:trim(data.bank),J:trim(data.note)}
    const duplicate=rows.find(i=>{
      const at=c=>clean(v.field(c+i).value)
      return money(at('G'))===amount&&(!at('A')||at('A')===clean(account.tag)||at('A').split('(')[0]===account.tag)&&
        [...(isIncome?'BD':'BDE')].every(c=>at(c)===clean(values[c]))
    })
    const changes=Object.entries(values).filter(([,val])=>val!=='').map(([col,val])=>v.parse(col+r,String(val)))
    return {r,changes,duplicate}
  }
  function mount(owner,group,panel){
    const v=owner.view,info=inspect(v,group)
    if(!info)return
    const {accounts,isIncome,r,reason,site}=info,action=isIncome?'수입':'지출',day=v.g.input.day
    const business=({1:'상가',2:'병원',3:'아키디컬'})[v.g.input.g]
    const option=(val,name=val)=>`<option value="${esc(val)}">${esc(name)}</option>`
    const field=(name,label,placeholder,required=false)=>`<label>${label}<input id="eg-${name}" maxlength="160" placeholder="${placeholder}" ${required?'required':''}></label>`
    const original=$('sr-original')
    original.insertAdjacentHTML('beforebegin',`<div class="eg-switch">
      <button type="button" id="eg-mode" aria-pressed="true">한 건 입력</button>
      <button type="button" id="eg-list" aria-pressed="false">원본 행 목록</button></div>
      <div id="eg-body">${reason?`<p>${esc(reason)}</p><button type="button" id="eg-resolve">${info.review?'전월 복사 내역 확인':'원본 행 목록 보기'}</button>`:`
      <form id="eg-form" autocomplete="off">
        <p class="eg-day">${esc(day)} · ${business} 경리일보 <strong>${action} 1건</strong></p>
        <div class="eg-fields">
          <div class="eg-choice"><label>${isIncome?'입금':'출금'} 계좌<select id="eg-account">
            <option value="">자금현황에서 선택</option>${accounts.map(a=>site&&!a.r?`<option disabled>${esc(a.label)} · 빈 행 없음</option>`:option(a.tag,a.label)).join('')}</select></label>
            ${field('custom','계좌 직접 입력','목록에 없는 계좌명')}</div>
          ${site?field('category','계정',isIncome?'예) 임대료':'예) 소모품비',true):isIncome?`<div class="eg-choice"><label>수입 내역<select id="eg-kind"><option value="">종류 선택</option>${kinds.map(k=>option(k)).join('')}</select></label>${field('customKind','수입 내역 직접 입력','목록에 없는 수입 내역')}</div>`:
            field('category','계정과목','예) 소모품비',true)+field('payee','업체명','예) 문구점',true)}
          <label>금액 (원)<input id="eg-amount" inputmode="numeric" maxlength="21" placeholder="${isIncome?'예) 41,500':'예) 3,200'}" required></label>
          ${site?field('detail','내역',isIncome?'예) 당월 임대료 입금':'예) 복사용지 구입',true):field('detail',isIncome?'세부 내역 (선택)':'지출 내역',isIncome?'예) 외래 진료비':'예) 복사용지 구입',!isIncome)}
        </div>
        <details><summary>${site||isIncome?'비고':'계좌번호 · 비고'} (선택)</summary>
          <div class="eg-fields">${site||isIncome?'':field('bank','계좌번호','받는 분의 계좌번호') }${field('note','비고','추가 메모')}</div>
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
    if(reason){
      $('eg-resolve').onclick=()=>{
        if(info.review&&$('fs-clean-month')){panel.close();$('fs-clean-month').click()}
        else toggle(false)
      }
      return
    }
    const form=$('eg-form'),alert=$('eg-error'),confirm=$('eg-confirm')
    const preview=()=>{
      const amount=money($('eg-amount').value)
      const custom=trim($('eg-custom').value)
      const account=resolve(info,{account:$('eg-account').value,custom})
      const hint=account?.custom?' · 자금현황에 신규 계좌 추가 · 기초잔액 0원 (수정 가능)':account?.append?' · 새 거래 행 추가':''
      if(site){
        if(custom&&!account&&!info.free){
          $('eg-preview').textContent='독립된 빈 행이 없습니다. 실제 반영할 계좌를 목록에서 선택하면 입력한 계좌명은 비고에 기록됩니다.'
          return
        }
        const i=account?.r
        $('eg-preview').textContent=i?`원본 ${i}행 · 계좌 ${account.a} · 날짜 C${i} · 계정 G${i} · 내역 K${i} · 금액 S${i}`+
          (amount?' ('+amount.toLocaleString('ko-KR')+'원)':'')+(account.addr?' · 자금현황 '+account.addr+' 확인':'')+hint:
          '계좌를 선택하면 해당 계좌의 빈 행과 금액이 반영될 칸을 보여 드립니다.'
        return
      }
      const fields=isIncome?`수입 내역 B${r} · 세부 D${r}`:`계정과목 B${r} · 업체 D${r} · 내역 E${r}`
      $('eg-preview').textContent=`원본 ${r}행 · 계좌 A${r} · ${fields} · 금액 G${r}`+
        (amount?' ('+amount.toLocaleString('ko-KR')+'원)':'')+(account?.addr?' · 자금현황 '+account.addr+' 확인':'')+hint
    }
    preview()
    form.oninput=e=>{
      if(e.target===confirm)return
      if(e.target.id==='eg-custom')$('eg-account').value=''
      if(e.target.id==='eg-account')$('eg-custom').value=''
      if(e.target.id==='eg-customKind')$('eg-kind').value=''
      if(e.target.id==='eg-kind')$('eg-customKind').value=''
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
    form.onsubmit=async e=>{
      e.preventDefault()
      if(submitted||!panel.open)return
      try{
        if(v.g.working||v.g.needsRefresh||v.g.model.paper!==v.p)throw Error('원본을 다시 계산하는 중입니다. 잠시 뒤 다시 시도하세요.')
        const data=Object.fromEntries(['account','custom','kind','customKind','category','payee','detail','amount','note','bank'].map(k=>[k,$('eg-'+k)?.value]))
        const result=plan(v,group,data,site?resolve(info,data)?.r:r)
        if(result.duplicate&&!confirm.checked){
          $('eg-duplicate').hidden=false
          throw Error(`${result.duplicate}행에 같은 내역과 금액이 있습니다. 추가할 거래인지 확인하세요.`)
        }
        submitted=true
        $('eg-submit').disabled=true
        const choice=resolve(info,data)
        if(choice.custom||choice.append){
          $('eg-cancel').disabled=true
          $('eg-preview').textContent='계좌와 합계를 검산하고 있습니다…'
          await v.g.addLedgerAccount(choice,result,group.role,!!site)
          return
        }
        v.record(result.changes)
        panel.close()
        owner.shown.add(result.r)
        v.layout()
        v.go((site?'S':'G')+result.r)
      }catch(err){submitted=false;$('eg-submit').disabled=$('eg-cancel').disabled=false;preview();alert.textContent=err.message;alert.hidden=false}
    }
  }
  self.EntryGuide={inspect,plan,mount}
})()
