// Read the saved hospital ledger in the local worker. Detail rows and account
// movements are separate sources. Never add the account totals a second time.
;(()=>{
  'use strict'
  const clean=v=>String(v??'').normalize('NFKC').replace(/\s+/g,'')
  const text=(s,a)=>String(s[a]?.v??'').trim()
  const empty=v=>v==null||String(v).trim()===''
  const types=['bank','cash','card','care','other']
  const amounts=()=>Object.fromEntries(types.map(k=>[k,null]))
  const validDay=d=>/^\d{4}-\d\d-\d\d$/.test(d)&&Number.isFinite(Date.parse(d))&&new Date(d).toISOString().slice(0,10)===d
  const pad=n=>String(n).padStart(2,'0')
  function dayOf(v,wb){
    if(/^\d{5,7}(?:\.\d+)?$/.test(clean(v))){
      const n=Math.floor(+v)+(wb.Workbook?.WBProps?.date1904?1462:0)
      return new Date((n-25569)*86400000).toISOString().slice(0,10)
    }
    const m=clean(v).match(/^(\d{4})[.년/-]?(\d\d?)[.월/-]?(\d\d?)(?:일|\.|T.*)?$/)
    return m?m[1]+'-'+pad(m[2])+'-'+pad(m[3]):''
  }
  // A cash receipt can be banked days after the collection date in B.
  function collected(category,day){
    const dates=[...clean(category).matchAll(/(?:^|[^\d])(?:(\d{4})[.년/-])?(\d{1,2})[.월/-](\d{1,2})(?!\d)/g)]
    if(!dates.length)return day
    if(dates.length>1)return ''
    const [,y,m,d]=dates[0]
    const year=y||(+day.slice(0,4)-(+day.slice(5,7)===1&&+m===12?1:0))
    const result=year+'-'+pad(m)+'-'+pad(d)
    return validDay(result)&&result<=day?result:''
  }
  function kind(category){
    const c=clean(category)
    if(!c||/미분류|미확인|확인필요/.test(c))return 'unknown'
    if(/간병(?:비|료)/.test(c))return 'care'
    if(/카드(?:수입|입금|매출)/.test(c))return 'card'
    if(/현금(?:수입|입금|병원비)|병원비현금|현금진료비/.test(c))return 'cash'
    if(/외래정산|중간정산|퇴원정산|중도금|병원비계좌|계좌병원비/.test(c))return 'bank'
    return 'other'
  }
  function money(cell){
    if(!cell)return null
    if(cell.t==='e'||cell.F||cell.f&&!/^[\d\s()+\-*/.,]+$/.test(cell.f))return NaN
    if(empty(cell.v))return cell.f?NaN:null
    const t=String(cell.v).trim()
    if(typeof cell.v!=='number'&&!/^[+-]?(?:\d+|\d{1,3}(?:,\d{3})+)(?:\.\d+)?\s*원?$/.test(t))return NaN
    const n=Number(t.replace(/[,원]/g,''))
    return Number.isFinite(n)&&Math.abs(n)<=Number.MAX_SAFE_INTEGER?n:NaN
  }
  function blocks(s){
    if(!s||clean(s.E4?.v)!=='수입'||s.F4?.v&&clean(s.F4.v)!=='지출')return
    const sums=[]
    let pay=0,end
    for(let i=5;i<=350;i++){
      const caption=clean(s['A'+i]?.v)
      if(i<20&&/예금계|^총계/.test(caption)&&s['E'+i]?.f&&end==null)end=i-1
      if(i>=20&&/지출내역/.test(caption))pay=i
      const f=clean(s['G'+i]?.f).toUpperCase().replace(/\$/g,'')
      const m=/^SUM\(G(\d+):G(\d+)\)$/.exec(f)
      // Earlier hospital templates start at row 18 or 19. No fixed block length.
      if(m&&+m[1]>=18&&+m[1]<=+m[2]&&+m[2]<i)sums.push({first:+m[1],last:+m[2],total:i})
    }
    const left=sums.filter(b=>b.total<pay),right=sums.filter(b=>b.first>pay)
    if(!pay||!left.length||!right.length||left.length>2||right.length>2||sums.length!==left.length+right.length)return
    const overlaps=[]
    for(const [detail,transfer] of [left,right]){
      if(transfer&&transfer.first<=detail.total){
        if(transfer.first<=detail.last||!/대체|이체/.test(clean(s['A'+transfer.total]?.v)))return
        overlaps.push('G'+transfer.total)
      }
    }
    if([left[0],right[0]].some(b=>/대체|이체/.test(clean(s['A'+b.total]?.v))))return
    return {left,right,end:end??14,overlaps}
  }
  function read({wb,day,sheet,edited=[]}){
    const out={valid:false,day,sheet,income:amounts(),expenses:[],receipts:[],issues:[],notes:[],
      holdIncome:false,holdExpenses:false,holdTypes:[],reportHoldTypes:[],reportIncome:amounts(),reportDays:[]}
    const {issues,notes,income,receipts,expenses,reportIncome}=out
    const stop=msg=>{
      out.holdExpenses=out.holdIncome=true
      out.holdTypes=types.slice();out.reportHoldTypes=types.slice()
      issues.push(msg)
      return out
    }
    if(!wb?.Sheets||!validDay(day))return stop('경리일보 작성일을 확인하세요.')
    const candidates=wb.SheetNames.filter(name=>{
      const s=wb.Sheets[name]
      return s&&clean(s.E4?.v)==='수입'&&dayOf(s.D3?.v,wb)===day
    })
    if(candidates.length!==1||sheet&&candidates[0]!==sheet)return stop('경리일보 D3의 작성일, 대상 시트 및 같은 날짜 중복을 확인하세요.')
    out.sheet=candidates[0]
    const s=wb.Sheets[out.sheet],layout=blocks(s)
    if(!layout)return stop('병원 경리일보의 수입·지출 명세와 합계 수식 범위를 확인하세요.')
    if(layout.overlaps.length)issues.push(layout.overlaps.join(', ')+'의 대체 합계에 앞 소계가 포함됩니다. 명세와 대체 금액을 분리했습니다.')
    const changed=new Set(edited)
    const held=new Set(),reportHeld=new Set(),earlier=new Set()
    const holdAll=()=>types.forEach(k=>held.add(k))
    const add=(obj,k,n)=>{obj[k]=(obj[k]??0)+n}
    function top(c){
      const rows=[]
      for(let i=5;i<=layout.end;i++){
        const amount=money(s[c+i])
        if(amount===null||amount===0)continue
        rows.push({id:c+i,account:text(s,'A'+i),amount})
      }
      return rows
    }
    function details([b,move],incoming){
      const label=incoming?'수입':'지출',list=incoming?receipts:expenses
      const accounts=top(incoming?'E':'F')
      const hold=()=>{if(incoming)holdAll();else out.holdExpenses=true}
      let account='',used=false,touched=false,movement=0,transferred=false
      for(let i=b.first;i<b.total;i++){
        const id='G'+i,amount=money(s[id])
        if(clean(s['A'+i]?.v))account=text(s,'A'+i)
        if(changed.has(id))touched=true
        if(amount===null)continue
        const category=text(s,'B'+i),type=kind(category)
        const caption=clean(category)
        if(/^(?:소계|합계|총계|예금대체|계좌간(?:이체|대체)|계좌대체)$/.test(caption)){
          issues.push(id+'의 소계 또는 계좌 대체를 명세에서 제외했습니다.');hold();continue
        }
        used=true
        if(i>b.last||!Number.isFinite(amount)||s['B'+i]?.t==='e'){
          issues.push(id+'의 금액·분류 또는 합계 범위를 확인하세요.')
          if(incoming&&type!=='unknown'&&s['B'+i]?.t!=='e')held.add(type)
          else hold()
          continue
        }
        if(!incoming){
          const payee=text(s,'D'+i),memo=text(s,'E'+i),note=text(s,'J'+i)
          if(!(category||payee||memo)||['D','E','J'].some(c=>s[c+i]?.t==='e')){
            issues.push(id+'의 지출 과목·거래처·내역을 확인하세요.');hold();continue
          }
          expenses.push({id,category,payee,memo,amount,account,note})
          continue
        }
        const reportDay=collected(category,day)
        receipts.push({id,category,amount,account,memo:text(s,'D'+i),note:text(s,'H'+i),type,reportDay})
        if(type==='unknown'){
          issues.push(id+'의 수입 종류를 구분할 수 없어 수입 반영을 보류합니다.')
          hold();continue
        }
        add(income,type,amount)
        if(reportDay!==day){
          if(reportDay&&reportDay.slice(0,7)===day.slice(0,7))earlier.add(reportDay)
          notes.push(id+' 수납일 '+(reportDay||'확인 필요')+' · 당일 보고 합산에서 제외했습니다.')
        }
      }
      // Some older templates exclude the first and/or last transfer from their
      // SUM range. Inspect the whole transfer section, not its stored subtotal.
      if(move)for(let i=b.total+1;i<move.total;i++){
        const n=money(s['G'+i])
        if(n!==null&&n!==0){transferred=true;movement+=n}
      }
      const sum=accounts.reduce((a,x)=>a+x.amount,0)
      if(used){
        if(accounts.length&&sum!==list.reduce((n,x)=>n+x.amount,0)+movement)
          issues.push('상단 '+label+'과 명세·계좌이동 합계가 다릅니다. 연결에는 명세 금액만 사용합니다.')
        return
      }
      if(touched){
        // A deliberately cleared last line must remove only our own old
        // downstream entries, even if an account total is still being edited.
        if(accounts.length&&sum!==movement)issues.push('지운 '+label+' 명세와 상단 계정 합계가 다릅니다. 계정별 자금 현황을 확인하세요.')
        return
      }
      if(accounts.length&&(!transferred||sum!==movement)){
        if(incoming&&!transferred){
          // Only a uniquely named account can stand in for absent details.
          const known=new Set()
          for(const row of accounts){
            const title=clean(row.account)
            const type=/공단/.test(title)?'other':kind(title)
            if(type==='unknown'||type==='other'&&!/공단|건강보험|의료급여/.test(title)){
              issues.push(row.id+'의 '+label+' 계정만으로는 병원비와 간병비 등 거래 구분을 확정할 수 없습니다.')
              continue
            }
            if(!Number.isFinite(row.amount)){held.add(type);continue}
            known.add(type)
            add(income,type,row.amount)
            receipts.push({...row,type,category:row.account,memo:'',note:'',reportDay:day})
          }
          for(const k of types)if(!known.has(k))held.add(k)
          if(known.size)notes.push('수입 명세가 없어 거래 종류가 명확한 상단 계정만 사용했습니다.')
        }else{
          hold();issues.push('상단 '+label+'만으로는 거래를 구분할 수 없습니다. '+label+' 명세를 입력하세요.')
        }
      }else{
        hold();notes.push(label+' 명세가 비어 있어 다른 파일의 이전 입력을 유지합니다.')
      }
    }
    details(layout.left,true)
    details(layout.right,false)
    out.holdTypes=[...held];out.holdIncome=held.size===types.length
    // Ledger totals use the posting date. A report uses only receipts for its
    // own collection date. A prior receipt is flagged, never back-posted here.
    let bankDetail=false,careBank=false
    for(const r of receipts){
      const k=r.type
      if(k==='unknown')continue
      const cashCare=k==='care'&&/현금/.test(clean(r.category))
      if(r.reportDay!==day){
        if(!r.reportDay)reportHeld.add(cashCare?'cash':k)
        continue
      }
      if(k==='bank'&&!/병원비계좌|계좌병원비/.test(clean(r.category)))bankDetail=true
      if(k==='care'&&!cashCare)careBank=true
      // Cash care receipts appear in the cash line of the daily office report.
      add(reportIncome,cashCare?'cash':k,r.amount)
      if(cashCare)reportHeld.add('care')
    }
    if(bankDetail&&careBank){
      out.mixedCare=true
      reportHeld.add('bank')
      issues.push('계좌 정산과 간병비가 함께 있습니다. 일일보고서의 병원비 계좌수입 기준을 확인하세요.')
    }
    for(const k of held)reportHeld.add(k)
    for(const k of types)if(income[k]!==null&&reportIncome[k]===null)reportHeld.add(k)
    out.reportDays=[...earlier].sort()
    out.reportHoldTypes=[...reportHeld]
    out.valid=true
    return out
  }
  self.FlowSource={read}
})()
