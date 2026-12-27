// Journal dates record postings, not bank transfers. Reconcile the journal
// internally and leave the cash-side decision to the person closing the day.
;(()=>{
  'use strict'
  const clean=v=>String(v??'').normalize('NFKC').replace(/\s/g,'')
  const at=(s,a)=>clean(s[a]?.v)
  function shapes(wb){
    const list=[]
    for(const [i,n] of (wb?.SheetNames||[]).entries()){
      const s=wb.Sheets[n]
      if(!s||wb.Workbook?.Sheets?.[i]?.Hidden||/샘플|견본|테스트|예시|test|sample/i.test(n))continue
      const t={s,i,n,old:!!wb.Workbook?.WBProps?.date1904}
      if(at(s,'B3')==='거래일자'&&at(s,'C3')==='입금'&&at(s,'D3')==='출금'){
        list.push({...t,legacy:true})
        continue
      }
      for(const h of [1,4]){
        if(!['일자','날짜'].includes(at(s,'A'+h))||!/^적요란?$/.test(at(s,'B'+h)))continue
        const cols=['CDE','DEF','EFG'].find(cs=>[...cs].every((c,j)=>at(s,c+h)===['차변','대변','잔액'][j]))
        if(cols)list.push({...t,h,cols})
      }
    }
    return list
  }
  const scan=wb=>shapes(wb).length>0
  const year=v=>{
    const set=new Set([...clean(v).matchAll(/(?:^|\D)((?:19|20)\d{2})(?!\d)/g)].map(m=>m[1]))
    return set.size===1?[...set][0]:''
  }
  function date(v,y,old){
    if(typeof v==='number'&&v>0&&v<100000)return new Date((Math.floor(v)+(old?1462:0)-25569)*86400000).toISOString().slice(0,10)
    const m=clean(v).match(/^(?:(\d{4})[년./-])?(\d\d?)[월./-](\d\d?)(?:일|\.)?$/)
    if(!m)return ''
    const d=(m[1]||y||'????')+'-'+m[2].padStart(2,'0')+'-'+m[3].padStart(2,'0')
    return d.startsWith('?')||Number.isFinite(Date.parse(d))&&new Date(d).toISOString().slice(0,10)===d?d:''
  }
  function money(c){
    if(!c||c.t==='z'||!c.f&&!c.F&&c.t!=='e'&&!clean(c.v))return 0
    const v=clean(c.v)
    if(c.t==='e'||!/^[-+]?(?:\d+|\d{1,3}(?:,\d{3})+)$/.test(v))return NaN
    const n=Number(v.replaceAll(',',''))
    return Number.isSafeInteger(n)?n:NaN
  }
  function rowNumbers(s,h){
    return [...new Set(Object.keys(s).filter(a=>/^[A-G]\d+$/.test(a)).map(a=>+a.slice(1)).filter(r=>r>h))].sort((a,b)=>a-b)
  }
  function journal(t,day,hint){
    const {s,i,n,h,cols,old}=t
    const period=year(h===4?at(s,'D2'):'')||year(n)
    const y=period||year(hint)
    const hits=[],unknown=[],bad=new Set(),totals=[0,0],monthly=[0,0]
    let balance=0,side=0,month='',selected=false,verified=0,sums=0
    const add=(arr,values)=>{for(let j=0;j<2;j++)arr[j]+=values[j]}
    const audit=(values,expected,r)=>{
      for(let j=0;j<2;j++)if(!Number.isSafeInteger(expected[j])||values[j]!==expected[j])bad.add(cols[j]+r)
      sums++
    }
    for(const r of rowNumbers(s,h)){
      const label=at(s,'B'+r).replace(/[\[\]()]/g,'')
      const values=[...cols].map(c=>money(s[c+r]))
      const d=date(s['A'+r]?.v,y,old)
      if(!d&&['월계','누계'].includes(label)){
        if(selected)audit(values,label==='월계'?monthly:totals,r)
        continue
      }
      const opening=!d&&/^(전기|전월)이월$/.test(label)
      if(!d&&!opening)continue
      if(d.startsWith('?')){
        if(d.slice(4)===day.slice(4))unknown.push('A'+r)
        continue
      }
      if(!opening&&d.slice(0,7)!==month){
        month=d.slice(0,7)
        selected=month===day.slice(0,7)
        monthly.fill(0)
      }
      if(d===day)hits.push('A'+r)
      add(totals,values)
      if(!opening)add(monthly,values)
      if(!opening&&!selected&&d>day)continue
      const delta=values[0]-values[1],next=values[2]
      // Debit-normal and credit-normal accounts use opposite running signs.
      if(!side&&delta)side=next-balance===delta?1:next-balance===-delta?-1:0
      if(!Number.isSafeInteger(delta)||!Number.isSafeInteger(next)||(!side&&delta)||next-balance!==side*delta)
        bad.add(cols[2]+r)
      else if(d===day)verified++
      if(d===day&&(!values[0]&&!values[1]))bad.add(cols[0]+r)
      balance=next
    }
    if(!hits.length&&!unknown.length)return
    return {i,hits,unknown,bad,verified,sums,hinted:!period&&!!y}
  }
  // Some year-end lines carry earlier years forward. Follow explicit sums
  // of preceding rows in the same column, including undated subtotals.
  function subtotal(s,c,r,depth=0,budget={remaining:3000}){
    if(depth>6||--budget.remaining<0)return NaN
    const cell=s[c+r],f=clean(cell?.f).toUpperCase().replaceAll('$','')
    if(!f)return money(cell)
    const parts=f.startsWith('SUM(')&&f.endsWith(')')?f.slice(4,-1).split(','):f.split('+')
    let sum=0
    if(parts.length>32)return NaN
    for(const part of parts){
      const m=part.match(/^([CD])(\d+)(?::([CD])(\d+))?$/)
      if(!m||m[1]!==c||m[3]&&m[3]!==c)return NaN
      const first=+m[2],last=+(m[4]||m[2])
      if(first<=3||last<first||last>=r||last-first>1000)return NaN
      for(let j=first;j<=last;j++){
        sum+=subtotal(s,c,j,depth+1,budget)
        if(!Number.isSafeInteger(sum))return NaN
      }
    }
    return sum
  }
  function legacy(t,day){
    const {s,i,old}=t
    let y='',selected=false,sums=0
    const hits=[],unknown=[],bad=new Set(),values=[0,0]
    for(const r of rowNumbers(s,3)){
      const stamp=year(at(s,'A'+r))
      if(stamp&&stamp!==y){y=stamp;selected=false;values.fill(0)}
      const d=date(s['B'+r]?.v,y,old)
      if(!d){
        if(selected&&/^(?:소|합|총)?계$/.test(at(s,'A'+r))){
          for(const [j,c] of [...'CD'].entries()){
            if(!s[c+r]?.f&&!at(s,c+r))continue
            const expected=s[c+r]?.f?subtotal(s,c,r):values[j]
            if(!Number.isSafeInteger(expected)||money(s[c+r])!==expected)bad.add(c+r)
            sums++
          }
        }
        continue
      }
      if(d.startsWith('?')){
        if(d.slice(4)===day.slice(4))unknown.push('B'+r)
        continue
      }
      if(d===day){selected=true;hits.push('B'+r)}
      const a=money(s['C'+r]),b=money(s['D'+r])
      if(d===day&&(!Number.isSafeInteger(a+b)||!a&&!b))bad.add('C'+r)
      values[0]+=a;values[1]+=b
    }
    if(hits.length||unknown.length)return {i,hits,unknown,bad,sums,legacy:true}
  }
  const refs=arr=>[...arr].slice(0,5).join('·')
  function check(wb,ledger,day,g,yearHint){
    const out={active:false,notes:[],issues:[]}
    if(![1,3].includes(g)||date(day)!==day)return out
    for(const t of shapes(wb)){
      const a=t.legacy?legacy(t,day):journal(t,day,yearHint)
      if(!a)continue
      out.active=true
      const label=(a.i+1)+'번 시트 · '+(a.legacy?'간이 입출금표':'계정별 원장')
      if(a.unknown.length)out.issues.push(label+' 연도 미확인 · 같은 월일 '+a.unknown.length+'건의 귀속 연도를 확인하세요. '+refs(a.unknown))
      if(!a.hits.length)continue
      out.notes.push(label+' '+a.hits.length+'건 · '+refs(a.hits)+(a.hinted?' · 파일 경로의 연도 기준':''))
      if(a.bad.size)out.issues.push(label+' 금액·합계 또는 잔액 검산 필요 '+a.bad.size+'칸 · '+refs(a.bad))
      else if(a.verified||a.sums)out.notes.push(label+(a.verified?' 당일 잔액 '+a.verified+'건':'')+(a.sums?' 합계 '+a.sums+'곳':'')+' 검산 일치')
      out.issues.push(label+(a.legacy?'의 계좌 정보가 부족합니다. 통장과 직접 대조하세요.':'의 분개일과 실제 입출금일은 다를 수 있습니다. 경리일보와 직접 대조하세요.'))
    }
    return out
  }
  self.DayLedgers={scan,check}
})()
