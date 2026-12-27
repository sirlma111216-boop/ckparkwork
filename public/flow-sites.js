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
  const bank=s=>s.replace(/은행/g,'')
  const internal=v=>/예금대체|계좌대체|통장대체|계좌간(?:대체|이체)|내부이체|은행.*대체|^대체$/.test(v)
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
    if(top<8||top>18||!/총계|가용자금/.test(text(s,'A'+top)))return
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
  self.FlowSites={reconcile}
})()
