// Read-only checks for the monthly tabs in the two annual ledgers.
// Explicit transaction dates remain unchanged, even for a balanced period.
;(()=>{
  'use strict'
  const val=(s,a)=>s[a]?.v??''
  const trim=v=>String(v).normalize('NFKC').replace(/\s+/g,'')
  const text=(s,a)=>trim(val(s,a))
  const formula=(s,a)=>trim(s[a]?.f||'').replaceAll('$','').toUpperCase()
  const numeric=(s,a)=>{
    const c=s[a]
    if(!c||c.t==='z'||!c.f&&!c.F&&(c.v==null||c.v===''))return 0
    return c.t==='n'&&Number.isSafeInteger(c.v)?c.v:NaN
  }
  const prev=ym=>new Date(Date.parse(ym+'-01')-86400000).toISOString().slice(0,7)
  function date(v,old){
    if(typeof v==='number'&&v>0&&v<100000)return new Date((Math.floor(v)+(old?1462:0)-25569)*86400000).toISOString().slice(0,10)
    const m=trim(v).match(/^(\d{4})[년./-](\d\d?)[월./-](\d\d?)(?:일|\.)?(?:\([월화수목금토일]\))?$/)
    const d=m&&m[1]+'-'+m[2].padStart(2,'0')+'-'+m[3].padStart(2,'0')
    return d&&Number.isFinite(Date.parse(d))&&new Date(d).toISOString().slice(0,10)===d?d:''
  }
  const bank=s=>s.replace(/은행|[()]/g,'').replace(/^새마을금고$/,'새마을')
  const internal=v=>/예금대체|계좌대체|통장대체|계좌간(?:대체|이체)|내부이체|은행.*대체|(?:→|->).+대체$|^대체$/.test(v)
  const add=(r,key,msg)=>{if(!(r[key]||=[]).includes(msg))r[key].push(msg)}
  const remove=(r,msg)=>{r.issues=r.issues.filter(v=>v!==msg)}
  const carry='직전 장부 마감 잔액과 이월 잔액 불일치'
  const refs=rows=>rows.slice(0,12).map(t=>'C'+t.r).join('·')+(rows.length>12?' 외 '+(rows.length-12)+'건':'')
  function facts(s,ym,old){
    if(!s||text(s,'K6')!=='수입'||text(s,'O6')!=='지출')return
    const blocks=[]
    for(let r=14;r<=350;r++){
      const m=formula(s,'S'+r).match(/^SUM\(S(\d+):[SV](\d+)\)$/)
      if(m&&+m[1]>=14&&+m[1]<=+m[2]&&+m[2]<r)blocks.push({first:+m[1],last:+m[2],end:r})
    }
    if(blocks.length!==2||blocks[0].end>=blocks[1].first)return
    const top=blocks[0].first-4
    if(top<8||top>89||!/총계|가용자금/.test(text(s,'A'+top)))return
    const end=/예금계/.test(text(s,'A'+(top-1)))?top-1:top
    const accounts=new Map(),totals=[0,0,0,0]
    for(let r=7;r<end;r++){
      const key=text(s,'A'+r),values=[...'GKOS'].map(c=>numeric(s,c+r))
      if(!key&&values.every(n=>n===0))continue
      if(!key||accounts.has(key)||!values.every(Number.isSafeInteger)||values[0]+values[1]-values[2]!==values[3])return
      accounts.set(key,values)
      values.forEach((n,i)=>totals[i]+=n)
    }
    if(!accounts.size||!totals.every(Number.isSafeInteger)||!['K','O','S'].every((c,i)=>totals[i+1]===numeric(s,c+top)))return
    const items=[],net=[0,0]
    for(const [j,{first,last,end}] of blocks.entries()){
      if(text(s,'C'+(first-1))!=='날짜'||text(s,'S'+(first-1))!=='금액')return
      let sum=0
      for(let r=first;r<end;r++){
        const n=numeric(s,'S'+r)
        if(!Number.isSafeInteger(n)||n&&r>last)return
        if(!n)continue
        const f=formula(s,'S'+r)
        if(f&&(!/^\d+(?:\+\d+)*$/.test(f)||f.split('+').reduce((acc,v)=>acc+Number(v),0)!==n))return
        sum+=n
        const label=[text(s,'G'+r),text(s,'K'+r)].find(internal)
        if(!label)net[j]+=n
        const merged=s['!merges']?.find(t=>t.s.c===0&&t.s.r<r&&t.e.r>=r-1)
        const account=bank(text(s,'A'+(merged?merged.s.r+1:r)))
        items.push({j,r,n,label,account,day:date(val(s,'C'+r),old)})
      }
      if(!Number.isSafeInteger(sum)||sum!==numeric(s,'S'+end)||sum!==totals[1+j])return
    }
    const [opening,,,closing]=totals
    return {s,ym,top,blocks,accounts,opening,closing,items,net,off:items.filter(t=>!t.day.startsWith(ym+'-'))}
  }
  // Two independent sources must corroborate the corrected opening.
  // Every account must carry forward and the closing must reconcile.
  function continuous(a,b){
    if(!a||!b||a.closing!==b.opening||a.accounts.size!==b.accounts.size)return false
    return [...b.accounts].every(([k,v])=>a.accounts.get(k)?.[3]===v[0])
  }
  function duplicated(a,b){
    if(!a||!b.off.length||!a.items.length||b.off.length!==a.items.length||a.top!==b.top||
      JSON.stringify(a.blocks)!==JSON.stringify(b.blocks))return false
    const same=addr=>val(a.s,addr)===val(b.s,addr)&&formula(a.s,addr)===formula(b.s,addr)
    for(let r=7;r<=a.top;r++)if(![...'AGKOS'].every(c=>same(c+r)))return false
    return b.off.every(t=>[...'ACGKSW'].every(c=>same(c+t.r)))
  }
  function transfers(b){
    const moves=b.items.filter(t=>t.label)
    const pairs=new Map()
    for(const e of moves){
      const names=bank(e.label).match(/^([가-힣\d]+)(?:→|->)([가-힣\d]+)대체$/)
      if(!names||names[1]===names[2]||e.account!==names[e.j?1:2]||!e.day.startsWith(b.ym+'-'))return
      const key=JSON.stringify([e.label,e.n])
      if(!pairs.has(key))pairs.set(key,[])
      const row=pairs.get(key)
      if(row[e.j])return
      row[e.j]=e
    }
    const mismatches=[]
    for(const [incoming,outgoing] of pairs.values()){
      if(!incoming||!outgoing)return
      if(incoming.day!==outgoing.day)mismatches.push(incoming,outgoing)
    }
    return mismatches
  }
  function reconcile(wb,g,records){
    if(![1,3].includes(g))return
    const sheets=new Map(),old=!!wb?.Workbook?.WBProps?.date1904
    for(const [i,name] of wb.SheetNames.entries()){
      if(wb.Workbook?.Sheets?.[i]?.Hidden)continue
      const match=name.trim().match(/^((?:19|20|21)\d{2})[.년/-](1[0-2]|0?[1-9])월?$/)
      if(!match)continue
      const key=match[1]+'-'+match[2].padStart(2,'0')
      sheets.set(key,sheets.has(key)?null:wb.Sheets[name])
    }
    const entries=new Map(records.map(r=>[r.date,r]))
    for(const rec of records){
      if(!rec.issues.length||!sheets.get(rec.date))continue
      const b=facts(sheets.get(rec.date),rec.date,old)
      if(!b||b.closing!==rec.closing)continue
      const previous=prev(rec.date),prior=entries.get(previous)
      const a=facts(sheets.get(previous),previous,old)
      if(duplicated(a,b)){
        // A duplicated prior month is not proof of zero activity.
        rec.opening=rec.closing=null
        const newMoves=b.items.some(t=>t.label&&t.day.startsWith(b.ym+'-'))
        rec.issues=rec.issues.filter(s=>!s.includes('다른 달 거래')&&s!==carry&&(newMoves||s!=='계좌 대체 날짜·금액 불일치'))
        add(rec,'issues','다른 달 거래 '+b.off.length+'건이 전월과 동일합니다. 장부를 열어 전월 복사 내역을 확인하세요.')
        continue
      }
      if(!prior||!continuous(a,b)||prior.closing!==b.opening)continue
      const diff='기초 잔액과 수입·지출을 반영한 마감 잔액 불일치'
      if(rec.issues.includes(diff)&&rec.issues.every(v=>v===diff||v===carry)&&rec.opening!==b.opening&&!b.off.length&&
        b.net[0]===rec.income&&b.net[1]===rec.expense&&b.opening+rec.income-rec.expense===b.closing){
        rec.opening=b.opening
        remove(rec,diff)
        remove(rec,carry)
        add(rec,'advice','G'+b.top+' 기초 잔액 대신 전월 계좌별 마감과 당월 계좌별 기초의 일치 금액을 반영했습니다. 원본 합계는 확인하세요.')
      }
      const mismatches=transfers(b)
      if(!mismatches||b.opening+b.net[0]-b.net[1]!==b.closing)continue
      if(mismatches.length&&rec.issues.includes('계좌 대체 날짜·금액 불일치')){
        remove(rec,'계좌 대체 날짜·금액 불일치')
        add(rec,'issues','계좌 대체 날짜 확인 · '+refs(mismatches)+' 양쪽의 계좌와 금액은 일치하고 거래일이 다릅니다.')
        add(rec,'advice','같은 월의 한 쌍으로 확인한 내부 대체는 수입·지출에서 제외했습니다.')
      }
      // Never guess the posting day. Full-month totals are separate
      // from day-specific entries and are not used before month end.
      if(b.off.length&&b.off.length<b.items.length&&b.off.every(t=>!t.label&&t.day.startsWith(previous+'-'))&&
        rec.issues.every(s=>s.includes('다른 달 거래'))&&b.net.every(Number.isSafeInteger)){
        rec.bookTotals={income:b.net[0],expense:b.net[1]}
        rec.issues=['다른 달 거래 '+b.off.length+'건 · '+refs(b.off)+'의 실제 거래일을 확인하세요.']
        add(rec,'advice','기초 잔액과 명세 합계, 마감 잔액이 일치합니다. 월말 집계에는 장부 합계를 사용하고 일별 집계에서는 전월 날짜를 제외합니다.')
      }
    }
  }
  // These auxiliary sheets are not dated postings. Only their own arithmetic
  // is comparable; never feed a forecast or sales figure back into cash flow.
  function related(wb,g){
    const result=[]
    for(const [i,name] of wb.SheetNames.entries()){
      const s=wb.Sheets[name]
      if(!s||wb.Workbook?.Sheets?.[i]?.Hidden)continue
      const checks=[]
      const n=a=>s[a]?.t==='n'?numeric(s,a):NaN
      const total=(c,from,to)=>{
        let sum=0
        for(let r=from;r<=to;r++)sum+=n(c+r)
        checks.push(Number.isSafeInteger(sum)&&sum===n(c+(to+1)))
      }
      if(g===1&&text(s,'A1')==='상가손익현황'&&text(s,'B2')==='매출'&&text(s,'C2')==='비용'&&
        text(s,'D2')==='매출-비용'&&text(s,'A14')==='합계'){
        for(let r=3;r<=14;r++)checks.push(n('B'+r)-n('C'+r)===n('D'+r))
        for(const c of 'BCD')total(c,3,13)
        result.push({kind:'profit',checked:checks.length,matched:checks.every(Boolean)})
      }else if(g===3&&text(s,'A1')==='지출예상금액'&&text(s,'A4')==='대출이자'&&text(s,'A5')==='토지세'&&
        /필요예상금액/.test(text(s,'A10'))){
        for(const c of 'BCD')total(c,4,5)
        total('C',8,9)
        result.push({kind:'forecast',checked:checks.length,matched:checks.every(Boolean)})
      }
    }
    return result
  }
  const summary=()=>({income:0,expense:0,moveIn:0,moveOut:0})
  const changed=v=>v.income+v.moveIn-v.expense-v.moveOut
  function audit(wb,g,records,layouts,day){
    const old=!!wb.Workbook?.WBProps?.date1904,links=related(wb,g)
    for(const rec of records){
      if(!layouts.has(rec))continue
      const {s,list}=layouts.get(rec),top=list[0].first-4
      const until=/예금계/.test(text(s,'A'+(top-1)))?top-1:top
      const map=new Map(),monthly=summary(),issues=[],days=new Map()
      const warn=msg=>{if(!issues.includes(msg))issues.push(msg)}
      const start=d=>{
        if(!days.has(d))days.set(d,{date:d,...summary(),count:0,byAccount:new Map()})
        return days.get(d)
      }
      const current=day&&date(day,old)===day&&day.slice(0,7)===rec.date
      if(current)start(day)
      let opening=0,closing=0
      for(let row=7;row<until;row++){
        const name=bank(text(s,'A'+row)),[begin,inc,exp,end]=[...'GKOS'].map(c=>numeric(s,c+row))
        if(!name&&[begin,inc,exp,end].every(v=>v===0))continue
        if(!name||map.has(name)){warn('자금현황 계좌 구분 확인 필요');continue}
        if(![begin,inc,exp,end].every(Number.isSafeInteger)||begin+inc-exp!==end)
          warn('자금현황 '+row+'행의 기초·입출금·마감 잔액 불일치')
        opening+=begin;closing+=end
        map.set(name,{row,begin,end,inc,exp,...summary()})
      }
      if(!map.size||opening!==rec.opening||closing!==rec.closing)warn('계좌별 기초·마감 잔액 합계 확인 필요')
      for(const [side,{first,end,last}] of list.entries()){
        for(let r=first;r<end;r++){
          const n=numeric(s,'S'+r),d=date(val(s,'C'+r),old)
          if(!Number.isSafeInteger(n)){warn('금액 확인 필요 · S'+r);continue}
          if(!n){
            if(current&&d===day&&val(s,'S'+r)==='')warn('당일 거래의 금액 미입력 · S'+r)
            continue
          }
          if(r>last||!d.startsWith(rec.date+'-')){warn('당월 명세 범위·거래일 확인 필요');continue}
          const m=s['!merges']?.find(({s,e})=>s.c===0&&e.c<=1&&s.r<=r-1&&e.r>=r-1)
          const anchor=m?m.s.r+1:r,account=map.get(bank(text(s,'A'+anchor)))
          const move=internal(text(s,'G'+r))||internal(text(s,'K'+r))
          const field=move?side?'moveOut':'moveIn':side?'expense':'income'
          const t=start(d)
          t[field]+=n;t.count++;monthly[field]+=n
          if(!account){warn('거래 계좌를 확인할 수 없는 명세가 있습니다.');continue}
          if(!t.byAccount.has(account))t.byAccount.set(account,summary())
          t.byAccount.get(account)[field]+=n
          account[field]+=n
        }
      }
      for(const a of map.values()){
        if(a.income+a.moveIn!==a.inc||a.expense+a.moveOut!==a.exp)
          warn('자금현황 '+a.row+'행과 계좌별 입출금 명세 불일치')
      }
      for(const t of days.values())if(t.moveIn!==t.moveOut)warn('계좌 대체 입출금 일자·금액 확인 필요')
      const sheetIncome=numeric(s,'K'+top),sheetExpense=numeric(s,'O'+top)
      const detailIncome=numeric(s,'S'+list[0].end),detailExpense=numeric(s,'S'+list[1].end)
      const grossIn=monthly.income+monthly.moveIn,grossOut=monthly.expense+monthly.moveOut
      if(![grossIn,grossOut].every(Number.isSafeInteger)||sheetIncome!==grossIn||sheetExpense!==grossOut||
        detailIncome!==grossIn||detailExpense!==grossOut)warn('월간 자금현황·시트 소계와 당월 명세 합계 불일치')
      const matched=!issues.length&&!rec.issues.length
      const finite=n=>Number.isSafeInteger(n)?n:null
      rec.monthCheck={...monthly,opening:rec.opening,closing:rec.closing,matched,
        sheetIncome:finite(sheetIncome),sheetExpense:finite(sheetExpense),
        detailIncome:finite(detailIncome),detailExpense:finite(detailExpense),
        incomeDiff:finite(sheetIncome-grossIn),expenseDiff:finite(sheetExpense-grossOut),issues}
      rec.related=links
      if(!current)continue
      const balances=new Map([...map.values()].map(a=>[a,a.begin]))
      let total=opening
      const results=[]
      for(const t of [...days.values()].sort((a,b)=>a.date.localeCompare(b.date))){
        const {byAccount,...out}=t
        out.opening=matched?total:null
        total+=changed(t)
        out.closing=matched?total:null
        out.empty=matched&&!t.count
        out.accounts=[]
        out.issues=issues.slice()
        out.advice=[]
        if(!matched&&!t.count)out.income=out.expense=out.moveIn=out.moveOut=null
        if(matched)for(const [a,begin] of balances){
          const change=byAccount.get(a)||summary(),end=begin+changed(change)
          out.accounts.push({row:a.row,opening:begin,...change,closing:end})
          balances.set(a,end)
        }
        if(t.date===day)rec.day=out
        results.push(out)
      }
      rec.days=results
    }
  }
  self.FlowSites={reconcile,audit}
})()
