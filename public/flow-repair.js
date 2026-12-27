// Build a proposal for missing *whole days*. Never replace a partial entry,
// delete an existing cell or count transfers as operating income.
;(()=>{
  const present=c=>!!(c?.f||c?.F||c?.t==='e'||c?.v!=null&&c.v!=='')
  const valid=n=>Number.isSafeInteger(n)
  function plan(ledger,wb,ym,until){
    const target=FlowAudit.inspect(wb,'monthly',2).find(r=>r.date===ym)
    if(!target||target.issues.length||![target.income,target.expense].every(valid))return
    const filled=new Set(target.days.map(x=>x.date)),changed=[],days=[],edits=[]
    const out={days,edits,ym,base:{income:target.income,expense:target.expense}}
    const old=!!wb.Workbook?.WBProps?.date1904
    const rows=FlowAudit.inspect(ledger,'ledger',2).filter(r=>r.date.startsWith(ym+'-')&&r.date<=until&&!filled.has(r.date)&&(r.income||r.expense))
    function patch(day,changes){
      for(const e of changes){
        const s=wb.Sheets[e.sheet],before=s[e.addr]
        changed.push({s,a:e.addr,before})
        s[e.addr]={...before,v:e.raw,t:typeof e.raw==='number'?'n':'s'}
        edits.push({...e,day})
      }
    }
    try{
      for(const rec of rows){
        const day=rec.date
        if(![rec.income,rec.expense].every(valid)||rec.issues.some(i=>/명세 금액|결과 확인|중복|범위 밖|시트 일자/.test(i)))continue
        const src=FlowSource.read({wb:ledger,day,edited:[]})
        if(!src?.valid||src.holdTypes?.length||src.holdExpenses&&rec.expense!==0)continue
        // Do not fill a pre-existing, manually annotated date.
        const serial=Date.parse(day)/86400000+25569-(old?1462:0)
        const p=FlowMonthly.plan({wb,source:src,day,previous:null,recovery:true})
        if(!p.valid||!p.edits.length)continue
        const expenseName=Object.values(p.records).find(r=>r.sheet!==p.sheet)?.sheet
        if(expenseName&&Object.entries(wb.Sheets[expenseName]).some(([a,c])=>/^B\d+$/.test(a)&&c.v===serial&&[...'CDEFG'].some(k=>present(wb.Sheets[expenseName][k+a.slice(1)]))))continue
        if(p.edits.some(e=>present(wb.Sheets[e.sheet][e.addr])||e.raw===''||e.raw==null||typeof e.raw==='number'&&!valid(e.raw)))continue
        const inc=p.edits.filter(e=>e.sheet===p.sheet&&typeof e.raw==='number')
        const exp=p.edits.filter(e=>e.sheet!==p.sheet&&/^E\d+$/.test(e.addr))
        const income=inc.reduce((n,e)=>n+e.raw,0),expense=exp.reduce((n,e)=>n+e.raw,0)
        if(!inc.length&&!exp.length||income>rec.income||expense!==rec.expense||income<0||expense<0||income!==rec.income&&!p.issues.length)continue
        out.sheet=p.sheet
        days.push({date:day,income,expense,remaining:rec.income-income,records:p.records})
        patch(day,p.edits)
      }
    }finally{
      for(const {s,a,before} of changed.reverse())if(before)s[a]=before;else delete s[a]
    }
    if(!edits.length)return
    SheetItems.prepare(wb,out,edits)
    out.formulaCaches=SheetItems.totals(wb,out,edits)
    return out
  }
  function verify(wb,p){
    const r=FlowAudit.inspect(wb,'monthly',2).find(r=>r.date===p.ym)
    if(!r||r.issues.length)return false
    const index=new Map(r.days.map(d=>[d.date,d]))
    for(const k of ['income','expense']){
      if(r[k]!==p.base[k]+p.days.reduce((n,d)=>n+d[k],0)||p.days.some(d=>index.get(d.date)?.[k]!==d[k]))return false
    }
    return p.edits.every(e=>wb.Sheets[e.sheet]?.[e.addr]?.v===e.raw)
  }
  self.FlowRepair={plan,verify}
})()
