// Local audit only. Never pass worksheet names, labels or transaction details
// out of the reader. Amounts are verified against the detail cells before use.
;(()=>{
  'use strict'
  const text=(s,a)=>String(s[a]?.v??'').normalize('NFKC').replace(/\s+/g,'')
  const valid=v=>Number.isFinite(v)&&Math.abs(v)<=Number.MAX_SAFE_INTEGER
  const eq=(a,b)=>valid(a)&&valid(b)&&Math.abs(a-b)<0.0001
  const blank=c=>!c||!c.f&&!c.F&&(c.v==null||String(c.v).trim()==='')
  function amount(s,a,empty=0){
    const c=s[a]
    if(blank(c))return empty
    if(c.t==='e'||c.t==='b'||c.v==null)return null
    if(typeof c.v==='number')return valid(c.v)?c.v:null
    const x=text(s,a)
    if(x==='-')return 0
    if(!/^[+-]?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?원?$/.test(x))return null
    const n=Number(x.replace(/[,원]/g,''))
    return valid(n)?n:null
  }
  const pad=n=>String(n).padStart(2,'0')
  function dayOf(v,old){
    if(typeof v==='number'||/^\d{5,6}$/.test(v)){
      if(+v<1||+v>=100000)return ''
      const t=new Date((Math.floor(+v)+(old?1462:0)-25569)*86400000)
      return t.toISOString().slice(0,10)
    }
    const m=String(v??'').replace(/\s+/g,'').match(/^((?:19|20|21)\d\d)[년./-](\d\d?)[월./-](\d\d?)(?:일|\.)?(?:\([월화수목금토일]\))?$/)
    if(!m)return ''
    const d=m[1]+'-'+pad(m[2])+'-'+pad(m[3])
    return Number.isFinite(Date.parse(d))&&new Date(d).toISOString().slice(0,10)===d?d:''
  }
  function period(s){
    const x=s.match(/(?:^|\D)((?:19|20|21)\d{2})[.년/-](1[0-2]|0?[1-9])(?!\d)/)
    return x?x[1]+'-'+pad(x[2]):''
  }
  const formula=(s,a)=>String(s[a]?.f||'').replace(/[$\s]/g,'').toUpperCase()
  function ranges(s,col){
    const list=[]
    for(const a in s){
      if(a[0]!==col||!/^[A-Z][1-9]\d{0,3}$/.test(a))continue
      const m=formula(s,a).match(/^SUM\(([A-Z])(\d+):([A-Z])(\d+)\)$/)
      if(!m||m[1]!==col||!(m[3]===col||col==='S'&&m[3]==='V'))continue
      const first=+m[2],last=+m[4],end=+a.slice(1)
      if(first>0&&first<=last&&last<end)list.push({col,first,last,end})
    }
    return list.sort((a,b)=>a.end-b.end)
  }
  const create=date=>({date,income:null,expense:null,opening:null,closing:null,issues:[]})
  function flag(rec,msg){if(!rec.issues.includes(msg))rec.issues.push(msg)}
  function check(rec,s,a,expected,label){
    if(!valid(expected))return
    const v=amount(s,a,null)
    if(v===null)flag(rec,label+' 결과 확인 필요')
    else if(!eq(v,expected))flag(rec,label+' 불일치')
  }
  const transfer=v=>/예금대체|계좌대체|통장대체|계좌간(?:대체|이체)|내부이체|은행.*대체|(?:→|->).+대체$|^대체$/.test(v)
  function detail(rec,s,block,label,from=block.first,excludeMove=false){
    const {col,first,last,end}=block
    let total=0,moved=0
    for(let r=from;r<end;r++){
      const n=amount(s,col+r)
      if(n===null){flag(rec,label+' 명세 금액 확인 필요');return null}
      if(n&&(r<first||r>last))flag(rec,label+' 합계 범위 밖의 금액 포함')
      if(excludeMove&&transfer(text(s,(col==='D'?'C':'B')+r)))moved+=n
      total+=n
    }
    check(rec,s,col+end,total,label+' 합계')
    return valid(total-moved)?total-moved:null
  }
  function balance(rec,s,r,columns,income,expense,netIncome,netExpense){
    const [a,b,c,d]=columns
    rec.opening=amount(s,a+r,null)
    rec.closing=amount(s,d+r,null)
    if(rec.opening===null||rec.closing===null)flag(rec,'기초·마감 잔액 확인 필요')
    check(rec,s,b+r,income,'자금현황 수입과 명세')
    check(rec,s,c+r,expense,'자금현황 지출과 명세')
    if([rec.opening,rec.closing,netIncome,netExpense].every(valid)&&!eq(rec.closing,rec.opening+netIncome-netExpense))
      flag(rec,'기초 잔액과 수입·지출을 반영한 마감 잔액 불일치')
  }
  const titleOK=s=>/일일.*보고|총무과일보/.test(text(s,'B2'))
  function officeShape(s){
    const label=k=>Object.keys(s).find(a=>/^B\d+$/.test(a)&&text(s,a)===k)
    const from=+label('수입')?.slice(1),to=+label('지출')?.slice(1)
    if(!from||to<=from||!to)return
    const merge=s['!merges']?.find(m=>m.s.c===1&&m.e.c===1&&m.s.r===to-1)
    const last=merge?.e.r+1
    if(!(last>to)||text(s,'B'+(last+2))!=='기타'||formula(s,'D'+(to-1))!=='SUM(D'+from+':D'+(to-2)+')')return
    return {key:[from,to,last].join('/'),from,to,last}
  }
  function daily(s,name,report,old,stamps,shapes){
    let d=dayOf(s[report?'E5':'D3']?.v,old)
    if(!d)return
    const n=name.replace(/\s+/g,'').match(/^(?:(\d{4})[년.-])?(\d\d?)[월.-](\d\d?)일?$/)
    const stamp=d
    if(n&&((n[1]&&n[1]!==d.slice(0,4))||pad(n[2])+'-'+pad(n[3])!==d.slice(5))){
      // A copied date is only a candidate when the original date already has
      // its own tab. Never write into the conflicting sheet or move it silently.
      const named=dayOf((n[1]||d.slice(0,4))+'-'+pad(n[2])+'-'+pad(n[3]))
      if(!report||!named||named.slice(0,7)!==d.slice(0,7)||!stamps.has(d))return
      d=named
    }
    const rec=create(d)
    if(d!==stamp)flag(rec,'시트 일자와 E5 작성일('+stamp+')이 다름 · 시트 기준 임시 대조')
    if(report){
      const shape=officeShape(s),peer=shape&&shapes.get(shape.key)>=2
      if(!titleOK(s)){
        if(!peer||!n||d!==stamp||formula(s,'D'+shape.last)!=='SUM(D'+shape.to+':D'+(shape.last-1)+')')return
        ;(rec.advice??=[]).push('제목 누락 · 날짜와 같은 파일 내 수입·지출 서식으로 보고서 확인')
      }
      const list=ranges(s,'D').filter(x=>/^(총계|합계|계)$/.test(text(s,'C'+x.end)))
      const headings=Object.keys(s).filter(a=>/^B\d+$/.test(a))
      const start=kind=>headings.filter(a=>text(s,a)===kind).map(a=>+a.slice(1))
      const inc=start('수입'),out=start('지출')
      if(inc.length!==1||out.length>1)return
      const marked=Object.keys(s).filter(a=>/^C\d+$/.test(a)&&/^(총계|합계|계)$/.test(text(s,a))).map(a=>+a.slice(1)).filter(r=>r>inc[0]).sort((a,b)=>a-b)
      const a=marked[0],first=out[0]||a+1,b=marked[1]||(peer&&first===shape.to?shape.last:null)
      if(!a||first<=a||first>a+2||b&&b<=first)return
      const section=(from,to,label)=>{
        const block=list.find(x=>x.end===to)
        if(block&&block.first===from)return detail(rec,s,block,label,from,true)
        if(!to||to-from>150){flag(rec,label+' 합계 범위 확인 필요');return null}
        let sum=0,moved=0
        for(let i=from;i<to;i++){
          const value=amount(s,'D'+i)
          if(!valid(value)){flag(rec,label+' 금액 확인 필요');return null}
          sum+=value
          if(transfer(text(s,'C'+i)))moved+=value
        }
        const total=amount(s,'D'+to,null)
        if(total!==null&&!eq(sum,total))flag(rec,label+' 명세 합과 기존 총계가 다름')
        else if(total===null&&!blank(s['D'+to]))flag(rec,label+' 총계 수식 오류')
        else (rec.advice??=[]).push(label+' 총계 수식이 없어 명세를 직접 합산')
        return sum-moved
      }
      rec.income=section(inc[0],a,'수입')
      if(!out.length){
        if(!list.find(x=>x.end===b&&x.first===first)||text(s,'B'+first))return
        ;(rec.advice??=[]).push('지출 제목이 비어 있어 연속된 두 번째 총계 수식으로 지출 범위 확인')
      }
      rec.expense=section(first,b,'지출')
      return rec
    }
    if(text(s,'E4')!=='수입'||text(s,'F4')!=='지출')return
    const list=ranges(s,'G').filter(b=>b.first>=18)
    const type=(b,t)=>text(s,'A'+b.end).includes('예금'+t)||text(s,'A'+(b.first-2)).includes(t+'내역')
    const left=list.filter(b=>type(b,'수입')),right=list.filter(b=>type(b,'지출'))
    if(left.length!==1||right.length!==1||left[0].end>=right[0].first)return
    const inc=left[0],exp=right[0]
    rec.income=detail(rec,s,inc,'수입',inc.first,true)
    rec.expense=detail(rec,s,exp,'지출',exp.first,true)
    // Only identifiable non-cash nursing receipts can explain an income gap.
    for(let i=inc.first;i<=inc.last;i++){
      const label=text(s,'B'+i),n=amount(s,'G'+i)
      if(n&&/간병(?:비|료)/.test(label)&&!/현금/.test(label))rec.bankCare=(rec.bankCare||0)+n
    }
    // Internal movements are checked against the account section only.
    function movement(block,limit){
      const rest=list.filter(b=>b.end>block.end&&b.end<limit)
      if(!rest.length)return 0
      if(rest.length!==1){flag(rec,'계좌 대체 구역 확인 필요');return null}
      const move=rest[0]
      const n=detail(rec,s,move,'계좌 대체',block.end+1)
      if(move.first<=block.end&&rec.issues.includes('계좌 대체 합계 불일치')){
        const i=rec.issues.indexOf('계좌 대체 합계 불일치')
        rec.issues[i]='G'+move.end+' 수식이 앞 소계 G'+block.end+'까지 포함 · 대체 명세를 따로 합산'
      }
      return n
    }
    const leftMove=movement(inc,exp.first),rightMove=movement(exp,10000)
    if(!eq(leftMove,rightMove))flag(rec,'계좌 대체 입금·출금 불일치')
    const gross=(a,b)=>valid(a)&&valid(b)?a+b:null
    for(let r=6;r<inc.first;r++)if(/가용현금|가용자금|^총계/.test(text(s,'A'+r))){
      balance(rec,s,r,'DEFG',gross(rec.income,leftMove),gross(rec.expense,rightMove),rec.income,rec.expense)
      if(/예금계/.test(text(s,'A'+(r-1)))&&r>7){
        const accounts=Array.from({length:r-6},(_,i)=>amount(s,'D'+(5+i)))
        if(accounts.every(valid))check(rec,s,'D'+r,accounts.reduce((n,v)=>n+v,0),'계좌별 기초 잔액 합계')
        self.FlowStatement?.ledger(s,rec,r)
      }
      break
    }
    return rec
  }
  function series(rec){
    const days=new Map(),moves=new Map(),invalid=new Set()
    let other=0,missing=0,posted=0
    function post(field,date,n,internal=false){
      if(n===null){invalid.add(field);flag(rec,'명세 금액 확인 필요');return}
      if(!n)return
      if(!date)missing++
      else if(!date.startsWith(rec.date+'-'))other++
      else posted++
      if(internal){
        const id=date+'/'+n
        moves.set(id,(moves.get(id)||0)+(field==='income'?1:-1))
        return
      }
      if(!date||!date.startsWith(rec.date+'-'))return
      if(!days.has(date))days.set(date,{date,income:0,expense:0})
      days.get(date)[field]+=n
      rec[field]+=n
    }
    function finish(){
      if(other)flag(rec,'다른 달 거래 '+other+'건 제외 · 이월 내역 확인')
      if(missing)flag(rec,'날짜 미확인 거래 '+missing+'건 제외')
      if([...moves.values()].some(Boolean))flag(rec,'계좌 대체 날짜·금액 불일치')
      for(const f of ['income','expense'])if(invalid.has(f)||!posted&&(other||missing))rec[f]=null
      rec.days=[...days.values()].sort(byDate)
      return rec
    }
    return {post,finish}
  }
  function annual(s,name,old,layouts){
    const n=name.trim().match(/^((?:19|20|21)\d{2})[.년/-](1[0-2]|0?[1-9])월?$/)
    if(!n||text(s,'K6')!=='수입'||text(s,'O6')!=='지출')return
    const date=n[1]+'-'+pad(n[2])
    if(period(text(s,'A2'))&&period(text(s,'A2'))!==date)return
    const list=ranges(s,'S').filter(b=>b.first>=14&&text(s,'C'+(b.first-1))==='날짜'&&text(s,'S'+(b.first-1))==='금액')
    if(list.length!==2||list[0].end>=list[1].first||
       !text(s,'A'+(list[0].first-2)).includes('수입')||!text(s,'A'+(list[1].first-2)).includes('지출'))return
    const rec=create(date),group=series(rec)
    layouts?.set(rec,{s,list})
    const totals=[]
    for(const [i,b] of list.entries()){
      totals.push(detail(rec,s,b,i?'지출':'수입'))
      const field=i?'expense':'income'
      rec[field]=0
      for(let r=b.first;r<b.end;r++)
        group.post(field,dayOf(s['C'+r]?.v,old),amount(s,'S'+r),transfer(text(s,'G'+r))||transfer(text(s,'K'+r)))
    }
    const r=list[0].first-4
    if(/총계|자금/.test(text(s,'A'+r)))balance(rec,s,r,'GKOS',...totals,...totals)
    return group.finish()
  }
  function monthlyPart(s,name,old){
    const title=text(s,'A1')
    const dates=[period(name),period(title),period(text(s,'A2'))].filter(Boolean)
    if(new Set(dates).size>1||/아키디[컬칼]|상가/.test(title))return
    const date=dates[0],list=[]
    if(title.includes('수입내역')||name.startsWith('수입')){
      for(const [col,first,h] of [['Q',8,5],['P',7,5],['P',4,3]]){
        if(!['입금일','일자'].includes(text(s,'A'+h)))continue
        for(const b of ranges(s,col))if(b.first===first)list.push({date,s,b,field:'income'})
      }
    }
    if(title.includes('지출내역')||name.startsWith('지출')){
      for(const b of ranges(s,'E')){
        const r=b.first-1
        if([3,4].includes(r)&&text(s,'B'+r)==='지출일'&&text(s,'E'+r)==='금액'&&text(s,'C'+r)==='거래처')
          list.push({date,s,b,field:'expense'})
      }
    }
    if(list.length!==1)return
    const part=list[0]
    // Some older two-sheet books have no year in the title. Accept only
    // one unambiguous period established by dated non-empty transactions.
    if(!date){
      const seen=new Set(),{b}=part
      for(let r=b.first;r<=b.last;r++)if(amount(s,b.col+r)){
        const d=dayOf(s[(part.field==='income'?'A':'B')+r]?.v,old)
        if(!d)return
        seen.add(d.slice(0,7))
      }
      if(seen.size!==1)return
      part.date=[...seen][0]
      const m=title.match(/^(\d\d?)월/)
      if(m&&pad(m[1])!==part.date.slice(5))return
    }
    return part
  }
  function incomeDay(s,b,r,rec){
    const a=b.col+r,f=formula(s,a)
    if(!f)return amount(s,a)
    const terms=f.split('+')
    if(!terms.every(t=>/^[B-P]\d+$/.test(t)&&+t.slice(1)>=r&&+t.slice(1)<=r+1))return amount(s,a)
    const values=terms.map(t=>amount(s,t))
    if(!values.every(valid))return null
    const total=values.reduce((n,v)=>n+v,0)
    check(rec,s,a,total,'수입 일계')
    return total
  }
  function monthly(date,parts,old){
    const rec=create(date),group=series(rec)
    for(const field of ['income','expense']){
      const choices=parts.filter(p=>p.field===field)
      if(choices.length!==1){flag(rec,(field==='income'?'수입':'지출')+' 시트 누락 또는 중복');continue}
      const {s,b}=choices[0],income=field==='income'
      rec[field]=0
      let total=0
      const dates=new Set()
      for(let r=b.first;r<b.end;r++){
        const day=dayOf(s[(income?'A':'B')+r]?.v,old)
        const n=income?incomeDay(s,b,r,rec):amount(s,'E'+r)
        if(valid(n))total+=n
        if(income&&n!==0&&day&&day.startsWith(date+'-')){
          if(dates.has(day))flag(rec,'수입 날짜 중복')
          dates.add(day)
        }
        group.post(field,day,n,!income&&(transfer(text(s,'D'+r))||transfer(text(s,'F'+r))))
      }
      check(rec,s,b.col+b.end,total,(income?'수입':'지출')+' 합계')
    }
    return group.finish()
  }
  const byDate=(a,b)=>a.date.localeCompare(b.date)
  function inspect(wb,k,g,checkDay){
    const layouts=new Map()
    const old=!!wb?.Workbook?.WBProps?.date1904,months=new Map(),entries=new Map()
    const stamps=new Set(),shapes=new Map()
    if(k==='report')for(const [i,name] of (wb?.SheetNames||[]).entries()){
      const tab=wb.Sheets[name]
      if(!tab||wb.Workbook?.Sheets?.[i]?.Hidden)continue
      const shape=officeShape(tab)
      if(shape&&titleOK(tab)&&formula(tab,'D'+shape.last)==='SUM(D'+shape.to+':D'+(shape.last-1)+')')shapes.set(shape.key,(shapes.get(shape.key)||0)+1)
      const d=dayOf(tab.E5?.v,old)
      if(d&&!wb.Workbook?.Sheets?.[i]?.Hidden&&name===d.slice(5).replace('-','.'))stamps.add(d)
    }
    for(const [i,name] of (wb?.SheetNames||[]).entries()){
      const s=wb.Sheets[name]
      if(!s||wb.Workbook?.Sheets?.[i]?.Hidden||/테스트|예시|샘플|견본|연습|test|sample/i.test(name))continue
      if(k==='monthly'&&g===2){
        const part=monthlyPart(s,name,old)
        if(part){
          if(!months.has(part.date))months.set(part.date,[])
          months.get(part.date).push(part)
        }
        continue
      }
      const rec=g===2&&(k==='ledger'||k==='report')?daily(s,name,k==='report',old,stamps,shapes):
        k==='ledger'&&(g===1||g===3)?annual(s,name,old,layouts):null
      if(!rec)continue
      if(entries.has(rec.date)){
        const issue=create(rec.date)
        flag(issue,'같은 기간 시트 중복')
        entries.set(rec.date,issue)
      }else entries.set(rec.date,rec)
    }
    for(const [date,parts] of months)entries.set(date,monthly(date,parts,old))
    // An isolated, mistyped year on an MM.DD tab must not become a
    // spurious new period alongside an entire month of the previous year.
    const counts=new Map()
    for(const d of entries.keys())if(d.length===10)counts.set(d.slice(0,7),(counts.get(d.slice(0,7))||0)+1)
    if(counts.size===2){
      const [[main,n],[outlier,m]]=[...counts].sort((a,b)=>b[1]-a[1])
      if(n>=3&&m===1&&main.slice(5)===outlier.slice(5))
        for(const d of entries.keys())if(d.startsWith(outlier))entries.delete(d)
    }
    const records=[...entries.values()].sort(byDate)
    if(k==='ledger'&&[1,3].includes(g))self.FlowSites?.reconcile(wb,g,records)
    for(let i=1;i<records.length;i++){
      const prev=records[i-1],cur=records[i]
      if(g===2&&k==='ledger')self.FlowStatement?.carry(prev,cur)
      if(valid(prev.closing)&&valid(cur.opening)&&!eq(prev.closing,cur.opening))flag(cur,'직전 장부 마감 잔액과 이월 잔액 불일치')
    }
    if(layouts.size)self.FlowSites?.audit(wb,g,records,layouts,checkDay)
    return records
  }
  // A later working day legitimately changes the whole workbook. Compare
  // only the chosen day's cells on reopening a saved close-out check.
  async function dayStamp(wb,k,day,g){
    const old=!!wb.Workbook?.WBProps?.date1904,parts=[]
    for(const [i,name] of wb.SheetNames.entries()){
      const s=wb.Sheets[name]
      if(!s||wb.Workbook?.Sheets?.[i]?.Hidden)continue
      let rows
      if(k==='ledger'&&[1,3].includes(g)){
        const layouts=new Map(),rec=annual(s,name,old,layouts)
        if(!rec||rec.date!==day.slice(0,7)||dayOf(day,old)!==day)continue
        // Include the opening balances and earlier movements that determine
        // today's opening, but not later postings or mutable monthly totals.
        const {list}=layouts.get(rec),top=list[0].first-4
        rows=new Set()
        for(let r=7;r<=top;r++)for(const col of 'AG')rows.add(col+r)
        for(const {first,end} of list)for(let r=first;r<end;r++){
          const d=dayOf(s['C'+r]?.v,old)
          if(d!==day&&(!amount(s,'S'+r)||d>day||!d.startsWith(rec.date+'-')))continue
          const anchor=s['!merges']?.find(({s,e})=>s.c===0&&e.c<=1&&s.r<=r-1&&e.r>=r-1)
          rows.add('A'+(anchor?anchor.s.r+1:r))
          for(const col of d===day?'ACGKSW':'CS')rows.add(col+r)
        }
        parts.push([g,day,name,list,[...rows].sort().map(a=>[a,s[a]?.t,s[a]?.f,s[a]?.v])])
        continue
      }else if(k==='monthly'){
        const part=monthlyPart(s,name,old)
        if(!part||part.date!==day.slice(0,7))continue
        const {b,field}=part,income=field==='income'
        rows=new Set()
        for(let r=b.first;r<b.end;r++){
          if(dayOf(s[(income?'A':'B')+r]?.v,old)!==day)continue
          rows.add(r)
          if(income&&r+1<b.end&&!dayOf(s['A'+(r+1)]?.v,old))rows.add(r+1)
        }
        if(!rows.size)continue
      }else if(dayOf(s[k==='report'?'E5':'D3']?.v,old)!==day)continue
      const cells=Object.keys(s).filter(a=>/^[A-Z]+\d+$/.test(a)&&!blank(s[a])&&
        (!rows||rows.has(parseInt(a.replace(/^[A-Z]+/,''),10))))
      parts.push([name,cells.sort().map(a=>[a,s[a].t,s[a].f,s[a].v])])
    }
    if(!parts.length||k!=='monthly'&&parts.length!==1)return
    const digest=await crypto.subtle.digest('SHA-256',new TextEncoder().encode(JSON.stringify(parts)))
    return Array.from(new Uint8Array(digest),x=>x.toString(16).padStart(2,'0')).join('')
  }
  self.FlowAudit={inspect,dayStamp}
})()
