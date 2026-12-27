// Local comparison only. Never copy a payee, bank reference or memo into
// the result. A difference is explained only after the full day reconciles.
;(()=>{
  'use strict'
  const clean=v=>String(v??'').normalize('NFKC').replace(/\s+/g,'')
  const valid=Number.isSafeInteger
  const money=v=>!clean(v)||clean(v)==='-'?0:/^[+-]?(?:\d+|\d{1,3}(?:,\d{3})+)(?:\.0+)?원?$/.test(clean(v))?Number(clean(v).replace(/[,원]/g,'')):NaN
  const isDate=d=>/^\d{4}-\d{2}-\d{2}$/.test(d)&&Number.isFinite(Date.parse(d))&&new Date(d).toISOString().slice(0,10)===d
  function day(v,wb){
    if(/^\d{5}(?:\.\d+)?$/.test(clean(v)))return new Date((Math.floor(+v)+(wb.Workbook?.WBProps?.date1904?1462:0)-25569)*86400000).toISOString().slice(0,10)
    const m=clean(v).match(/^(\d{4})[.년/-](\d\d?)[.월/-](\d\d?)(?:일|\.)?$/)
    const d=m&&m[1]+'-'+m[2].padStart(2,'0')+'-'+m[3].padStart(2,'0')
    return isDate(d)?d:''
  }
  function tabDate(name,d){
    const m=clean(name).match(/^(?:(\d{4})[년.-])?(\d\d?)[월.-](\d\d?)일?$/)
    if(!m)return d
    const t=(m[1]||d.slice(0,4))+'-'+m[2].padStart(2,'0')+'-'+m[3].padStart(2,'0')
    return isDate(t)&&t.slice(0,7)===d.slice(0,7)?t:''
  }
  const pair=()=>({med:0,care:0})
  function bucket(map,d){
    if(!map.has(d))map.set(d,pair())
    return map.get(d)
  }
  function ledger(wb,n,rec){
    if(!self.FlowSource)return
    const src=FlowSource.read({wb,day:rec.date,sheet:n})
    if(!src.valid||src.holdTypes.length)return
    const cash=new Map(),data={bank:0,care:0,card:0,other:0}
    let sum=0
    for(const e of src.receipts){
      if(!valid(e.amount))return
      sum+=e.amount
      if(e.type==='cash'||e.type==='care'&&clean(e.category).includes('현금')){
        if(!isDate(e.reportDay)||e.reportDay>rec.date)return
        bucket(cash,e.reportDay)[e.type==='cash'?'med':'care']+=e.amount
      }else if(Object.hasOwn(data,e.type)&&e.reportDay===rec.date)data[e.type]+=e.amount
      else return
    }
    if(sum!==rec.income)return
    return {...data,cash:[...cash].map(([date,v])=>({date,...v}))}
  }
  const channels={
    bank:/^(병원비계좌(?:수입|입금)|계좌병원비(?:수입)?)$/,
    cash:/^(병원비현금(?:수입|입금)|현금병원비(?:수입)?)$/,
    card:/^카드수입$/,care:/^간병(?:비|료)(?:수입)?$/
  }
  function report(ws,rec){
    const blocks=[]
    for(const a in ws){
      if(!/^D[1-9]\d{0,3}$/.test(a))continue
      const m=clean(ws[a]?.f).replace(/\$/g,'').match(/^SUM\(D(\d+):D(\d+)\)$/i)
      if(m&&+m[1]<=+m[2]&&+m[2]<+a.slice(1)&&clean(ws['B'+m[1]]?.v)==='수입')blocks.push([+m[1],+m[2]])
    }
    // A few printed reports carry a fixed total instead of a SUM.
    // Require the original titled block and reconcile against its audited sum.
    if(!blocks.length){
      const starts=Object.keys(ws).filter(a=>/^B[1-9]\d{0,3}$/.test(a)&&clean(ws[a]?.v)==='수입')
      if(starts.length!==1)return
      const from=+starts[0].slice(1)
      const end=Object.keys(ws).filter(a=>/^C[1-9]\d{0,3}$/.test(a)&&/^(총계|합계|계)$/.test(clean(ws[a]?.v)))
        .map(a=>+a.slice(1)).filter(r=>r>from).sort((a,b)=>a-b)[0]
      if(!end||end-from>150||clean(ws['B'+(end+1)]?.v)!=='지출')return
      blocks.push([from,end-1])
    }
    if(blocks.length!==1)return
    const [first,last]=blocks[0],seen=new Set(),data={bank:0,care:0,cash:0,card:0,other:0}
    let sum=0
    for(let i=first;i<=last;i++){
      const c=ws['D'+i],v=money(c?.v),title=clean(ws['C'+i]?.v)
      if(!valid(v)||c?.t==='e'||c?.f&&c.v==null||v&&!title)return
      const k=Object.keys(channels).find(k=>channels[k].test(title))||'other'
      if(k!=='other'&&seen.has(k))return
      seen.add(k)
      data[k]+=v;sum+=v
    }
    if(sum!==rec.income||!['bank','cash','card'].every(k=>seen.has(k)))return
    return {...data,separate:seen.has('care')}
  }
  function attach(wb,k,records){
    if(!['ledger','report'].includes(k))return records
    const byDate=new Map()
    for(const [i,n] of wb.SheetNames.entries()){
      if(wb.Workbook?.Sheets?.[i]?.Hidden)continue
      const dateCell=day(wb.Sheets[n]?.[k==='ledger'?'D3':'E5']?.v,wb)
      const d=tabDate(n,dateCell)
      if(!d||k==='ledger'&&dateCell!==d)continue
      byDate.set(d,byDate.has(d)?null:n)
    }
    for(const r of records){
      const n=byDate.get(r.date)
      if(!n||!valid(r.income))continue
      const data=k==='ledger'?ledger(wb,n,r):report(wb.Sheets[n],r)
      if(data)r.office=data
    }
    return records
  }
  // Exact paired layouts. The bank statement's deposit day and closing
  // day are separate. A receipt ledger without closing days cannot replace it.
  function evidence(wb,k){
    if(!self.ExcelMatch||!['bank','receipt','cash'].includes(k))return []
    const groups=new Map()
    for(const [channel,rows] of Object.entries(ExcelMatch.extract(wb,k))){
      const cash=channel==='cash',kb=channel==='kb'
      if(!cash&&!kb&&channel!=='hana')continue
      const {sheet,cols}=rows[0],s=wb.Sheets[sheet]
      if(wb.Workbook?.Sheets?.[wb.SheetNames.indexOf(sheet)]?.Hidden)continue
      if(cols.length!==(cash?5:11))continue
      const close=kb?'I':'K'
      if(k==='bank'&&(!['마감일','수납일'].includes(clean(s[close+1]?.v))||clean(s.A1?.v)!=='입금일'))continue
      for(const row of rows){
        const {date:d,row:i}=row
        if(!isDate(d))continue
        const id=d+(cash?'cash':'bank')
        if(!groups.has(id))groups.set(id,{date:d,office:{kind:cash?'cash':'bank',med:0,care:0,sameMed:0,sameCare:0,count:0}})
        const o=groups.get(id).office,nums=row.values.map(money)
        const med=nums[cash?3:8],care=nums[cash?4:9]
        const parts=cash?nums[1]+nums[2]:nums[4]+nums[5]+nums[6]+nums[7]
        if(row.invalid||!valid(med)||!valid(care)||med!==parts||!cash&&nums[10]!==med+care||cash&&o.count){
          o.invalid=true;continue
        }
        if(k==='bank'){
          const closed=day(s[close+i]?.v,wb)
          if(day(s['A'+i]?.v,wb)!==d||!closed||closed<d||
             money(s[(kb?'G':'I')+i]?.v)!==med||money(s[(kb?'H':'J')+i]?.v)!==care){
            o.invalid=true;continue
          }
          if(closed===d){o.sameMed+=med;o.sameCare+=care}
        }
        o.med+=med;o.care+=care;o.count++
      }
    }
    return [...groups.values()]
  }
  const read=(index,key)=>index.get(key)?.office
  const same=(a,b)=>a.med===b.med&&a.care===b.care
  function compare(books,until,off){
    const refs=new Map(),medical=new Set(),cash=new Map(),results=new Map()
    const end=isDate(until)?until:'9999-12-31'
    const holiday=typeof off==='function'?off:d=>[0,6].includes(new Date(d).getUTCDay())
    for(const b of books){
      if(b.g!==2||!['ledger','report','cash','receipt','bank'].includes(b.k))continue
      for(const d of b.medical||[])medical.add(d)
      for(const r of b.records||[]){
        if(!isDate(r.date)||r.date>end)continue
        const key=b.k+':'+(b.k==='receipt'?r.office?.kind+':':'')+r.date
        refs.set(key,refs.has(key)?null:r)
      }
    }
    for(const [key,r] of refs)if(key.startsWith('ledger:')&&r?.office)
      for(const x of r.office.cash){
        const a=bucket(cash,x.date)
        a.med+=x.med;a.care+=x.care
        if(x.date!==r.date)a.delayed=true
      }
    function confirmed(key,expected){
      if(!refs.has(key))return true
      const proof=read(refs,key)
      return !!proof&&!proof.invalid&&same(proof,expected)
    }
    function cutoff(d,l,r){
      const today=read(refs,'bank:'+d)
      if(!today||today.invalid||today.sameMed+today.sameCare!==r.bank+r.care||
         r.separate&&(today.sameMed!==r.bank||today.sameCare!==r.care))return false
      let med=0,care=0
      for(let i=0;i<=7;i++){
        const t=new Date(Date.parse(d)-86400000*i).toISOString().slice(0,10)
        if(i&&(!holiday(t)||refs.has('ledger:'+t)))break
        if(!refs.has('bank:'+t))continue
        const b=read(refs,'bank:'+t)
        if(!b||b.invalid||!confirmed('receipt:bank:'+t,b))return false
        med+=b.med;care+=b.care
        if(med===l.bank&&care===l.care)return true
      }
      return false
    }
    for(const [key,rec] of refs){
      if(!key.startsWith('ledger:')||!rec?.office)continue
      const d=rec.date,l=rec.office,report=refs.get('report:'+d),r=report?.office
      if(!r||rec.income===report.income||l.card!==r.card||l.other!==r.other)continue
      const reasons=[]
      let expected=rec.income
      const posted=l.cash.reduce((n,x)=>n+x.med+x.care,0)
      if(r.cash!==posted){
        const collected=cash.get(d)||pair()
        if(r.cash!==collected.med+collected.care||!collected.delayed&&!l.cash.some(x=>x.date!==d)||
           !confirmed('cash:'+d,collected)||!confirmed('receipt:cash:'+d,collected))continue
        reasons.push('현금 수납일·입금일 차이')
        expected+=r.cash-posted
      }
      if(l.bank+l.care!==r.bank+r.care){
        if(medical.has(d)&&!r.separate&&r.bank===l.bank&&l.care)reasons.push('계좌 간병비 제외 설정')
        else if(cutoff(d,l,r))reasons.push('통장 입금일·마감일 차이')
        else continue
        expected+=r.bank+r.care-l.bank-l.care
      }else if(r.separate&&(l.bank!==r.bank||l.care!==r.care))continue
      if(reasons.length&&expected===report.income)results.set(d,{income:reasons.join(' 및 ')+' 대조 완료'})
    }
    return results
  }
  self.FlowOffice={attach,evidence,compare}
})()
