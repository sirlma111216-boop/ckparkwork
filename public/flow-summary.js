// Compare only normalized records from the local auditor. The ledger is
// authoritative. A report or a monthly summary can never add more revenue.
;(()=>{
  'use strict'
  const valid=n=>Number.isFinite(n)&&Math.abs(n)<=Number.MAX_SAFE_INTEGER
  const differs=(a,b)=>valid(a)&&valid(b)&&Math.abs(a-b)>=0.0001
  const pad=n=>String(n).padStart(2,'0')
  const date=d=>/^\d{4}-\d\d-\d\d$/.test(d)&&Number.isFinite(Date.parse(d))&&new Date(d).toISOString().slice(0,10)===d
  const period=s=>/^\d{4}-(0[1-9]|1[0-2])$/.test(s)
  const total=(list,key)=>{
    if(!list.length||list.some(r=>!valid(r?.[key])))return null
    const n=list.reduce((n,r)=>n+r[key],0)
    return valid(n)?n:null
  }
  function daysFor(ym,end){
    const count=new Date(Date.UTC(+ym.slice(0,4),+ym.slice(5),0)).getUTCDate()
    return Array.from({length:count},(_,i)=>ym+'-'+pad(i+1)).filter(d=>d<=end)
  }
  function grouped(days){
    const a=[...days].map(d=>+d.slice(-2)).sort((x,y)=>x-y)
    const out=[]
    for(let i=0;i<a.length;i++){
      const start=a[i]
      while(a[i+1]===a[i]+1)i++
      out.push(start===a[i]?start+'일':start+'~'+a[i]+'일')
    }
    return out.join(', ')
  }
  function add(map,key,item){
    if(!map.has(key))map.set(key,[])
    map.get(key).push(item)
  }
  function messages(){
    const map=new Map()
    const note=(msg,d)=>{
      if(!map.has(msg))map.set(msg,new Set())
      if(d)map.get(msg).add(d)
    }
    const list=()=>[...map].map(([m,ds])=>ds.size?m+' · '+grouped(ds):m)
    return {note,list}
  }
  function build(months,books,off,until){
    const index=new Map(),medical=new Set()
    const end=date(until)?until:'9999-12-31'
    const office=self.FlowOffice?.compare(books,end,off)||new Map()
    const holiday=typeof off==='function'?off:d=>[0,6].includes(new Date(d).getUTCDay())
    for(const b of books){
      const {g,k}=b
      if(![1,2,3].includes(g)||k!=='ledger'&&!(g===2&&['report','monthly'].includes(k)))continue
      if(g===2)for(const d of b.medical||[])if(date(d))medical.add(d)
      for(const r of b.records||[]){
        const d=r.date
        if(g===2&&k!=='monthly'?!date(d)||d>end:!period(d)||d>end.slice(0,7))continue
        add(index,[g,k,d.slice(0,7)].join(':'),r)
      }
    }
    const results=new Map()
    function row(ym,g){
      const data=k=>index.get([g,k,ym].join(':'))||[]
      const issues=messages(),advice=messages(),warn=issues.note
      const out={ym,g,count:0,income:null,expense:null,opening:null,closing:null}
      const readIssues=(r,label,d)=>{for(const msg of r.issues||[])warn(label+' · '+msg,d);for(const msg of r.advice||[])advice.note(label+' · '+msg,d)}
      function one(k,label){
        const a=data(k)
        if(a.length!==1){warn(label+(a.length?' 중복 · 집계 보류':' 없음'));return null}
        readIssues(a[0],label)
        return a[0]
      }
      function perDay(list,label){
        const map=new Map()
        for(const r of list){
          if(!date(r.date)||r.date.slice(0,7)!==ym||r.date>end)continue
          readIssues(r,label,r.date)
          if(map.has(r.date)){warn(label+' 중복 · 해당 날짜 확인 필요',r.date);map.set(r.date,null)}
          else map.set(r.date,r)
        }
        return map
      }
      const keys=['income','expense'],labels={income:'수입',expense:'지출'}
      function compare(a,b,label,d){
        if(!a||!b)return
        for(const k of keys){
          if(!valid(a[k])||!valid(b[k])){warn(label+' '+labels[k]+' 확인 필요',d);continue}
          if(!differs(a[k],b[k]))continue
          if(label==='일일보고서'&&office.get(d)?.[k])advice.note(office.get(d)[k],d)
          else if(k==='income'&&label==='일일보고서'&&medical.has(d)&&valid(a.bankCare)&&!differs(a.income-a.bankCare,b.income))
            advice.note('일일보고서 수입 차이 · 병원비만 반영하도록 설정됨',d)
          else warn(label+' '+labels[k]+' 불일치',d)
        }
      }
      // A partly elapsed month may already contain future transactions.
      // Split it only when the detail rows fully reconcile to the original.
      function throughToday(rec,label){
        const days=rec.days||[]
        const filtered=perDay(days,label)
        const values={income:rec.income,expense:rec.expense}
        const future=days.some(r=>r.date>end)
        if(future)advice.note(label+' · 기준일 이후 거래 제외')
        for(const k of keys){
          if([...filtered.values()].includes(null))values[k]=null
          if(future){
            if(!valid(rec[k])||!valid(total(days,k))||differs(total(days,k),rec[k])){
              values[k]=null
              warn(label+' '+labels[k]+' 기준일 집계 확인 필요')
            }else values[k]=filtered.size?total([...filtered.values()],k):0
          }
        }
        if(rec.bookTotals&&end>=new Date(Date.UTC(+rec.date.slice(0,4),+rec.date.slice(5),0)).toISOString().slice(0,10))Object.assign(values,rec.bookTotals)
        return {filtered,values,future}
      }
      const allDays=daysFor(ym,end)
      if(!allDays.length)advice.note('아직 집계 기간이 아닙니다.')
      else if(g!==2){
        const rec=one('ledger','월별 경리장부')
        if(rec){
          const {filtered,values,future}=throughToday(rec,'월별 경리장부')
          const confirmed=values.income!=null||values.expense!=null
          out.count=[...filtered.values()].filter(Boolean).length
          out.income=values.income;out.expense=values.expense
          if(confirmed)out.opening=rec.opening
          if(confirmed&&!future)out.closing=rec.closing
          if(keys.some(k=>!valid(out[k]))&&!rec.issues?.length)warn('월별 경리장부 금액 확인 필요')
        }
      }else{
        const ledger=perDay(data('ledger'),'경리일보'),report=perDay(data('report'),'일일보고서')
        const monthly=one('monthly','월간 수입지출내역')
        const dates=[...ledger.keys()].sort(),records=dates.map(d=>ledger.get(d))
        out.count=records.filter(Boolean).length
        if(!ledger.size)warn('경리일보 없음')
        else for(const d of allDays)if(!holiday(d)&&!ledger.has(d))warn('영업일 경리일보 누락',d)
        if(!report.size)warn('일일보고서 없음')
        for(const [d,r] of report)if(!ledger.has(d)){
          if(holiday(d)&&r?.income===0&&r?.expense===0&&!r.issues?.length)advice.note('휴일 거래 없음 · 보고서 0원 확인',d)
          else warn('일일보고서만 있고 경리일보 없음',d)
        }
        if(dates.length){
          out.opening=records[0]?.opening
          out.closing=records.at(-1)?.closing
          for(const k of keys)out[k]=total(records,k)
          for(const [i,d] of dates.entries()){
            const a=records[i]
            if(!a)continue
            if(keys.some(k=>!valid(a[k])))warn('경리일보 금액 확인 필요',d)
            if(i&&differs(records[i-1]?.closing,a.opening))warn('경리일보 · 직전 장부 마감 잔액과 이월 잔액 불일치',d)
            if(report.size&&!report.has(d))warn('일일보고서 누락',d)
            else compare(a,report.get(d),'일일보고서',d)
          }
        }
        if(monthly){
          const {filtered,values}=throughToday(monthly,'월간 수입지출내역')
          if(dates.length)compare(out,values,'월간 수입지출내역')
          if(Array.isArray(monthly.days)){
            for(const d of dates){
              const r=ledger.get(d)
              if(!filtered.has(d)&&r&&(r.income||r.expense))warn('월간 수입지출내역 거래 누락',d)
              else compare(r,filtered.get(d),'월간 수입지출내역',d)
            }
            for(const [d,r] of filtered)if(!ledger.has(d)&&(r?.income||r?.expense))warn('월간 수입지출내역만 있고 경리일보 없음',d)
          }
        }
      }
      for(const k of ['income','expense','opening','closing'])if(!valid(out[k]))out[k]=null
      return {...out,issues:issues.list(),advice:advice.list()}
    }
    const get=(ym,g)=>{
      const key=ym+':'+g
      if(!results.has(key))results.set(key,row(ym,g))
      return results.get(key)
    }
    const output=[]
    for(const ym of new Set(months.filter(period))){
      const prev=new Date(Date.UTC(+ym.slice(0,4),+ym.slice(5)-2,1)).toISOString().slice(0,7)
      for(const g of [2,1,3]){
        const r=get(ym,g)
        if(valid(r.opening)&&differs(get(prev,g).closing,r.opening)&&!r.issues.some(x=>x.includes('이월 잔액 불일치')))
          r.issues.push('전월 마감 잔액과 이월 잔액 불일치')
        output.push(r)
      }
    }
    return output
  }
  self.FlowSummary={build}
})()
