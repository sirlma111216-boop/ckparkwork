// Runs only in an isolated workbook reader. The folder index contains shape
// flags, never the values of a transaction or an account.
;(()=>{
  'use strict'
  const clean=v=>String(v??'').normalize('NFKC').replace(/\s+/g,'')
  const visible=(wb,n,i)=>!!wb.Sheets[n]&&!wb.Workbook?.Sheets?.[i]?.Hidden
  const at=(s,a)=>clean(s[a]?.v)
  function index(wb,meta){
    const a={}
    if(meta.g===1||meta.g===3){
      if(DayBank.scan(wb))a.bank=true
      if(DaySales.scan(wb))a.sales=true
      if(self.DayApproval?.scan(wb))a.approval=true
      if(self.DayLedgers?.scan(wb))a.journal=true
    }
    for(const [i,n] of wb.SheetNames.entries()){
      if(!visible(wb,n,i))continue
      const s=wb.Sheets[n]
      if(at(s,'B1')==='카드번호'&&at(s,'E1')==='이용일자'&&at(s,'F1')==='청구금액')a.card=true
      if(['3','4'].some(r=>at(s,'B'+r)==='지출일'&&at(s,'C'+r)==='거래처'&&at(s,'E'+r)==='금액'))a.expense=true
    }
    return a
  }
  function evidence(out,k,wb,day,office){
    const records=FlowOffice.evidence(wb,k).filter(e=>e.date===day)
    for(const {office:o} of records){
      if(!o.count&&!o.invalid)continue
      out.active=out.evidence=out.external=true
      out[o.kind==='cash'?'cashSeen':'depositSeen']=true
      if(!office||o.invalid){out.issues.push('수납 날짜와 병원비·간병비 구분을 확인하세요.');continue}
      const cash=o.kind==='cash',label=cash?'현금 수납':'계좌 입금'
      const base=cash?office.cash?.find(t=>t.date===day)||{med:0,care:0}:{med:office.bank,care:office.care}
      if(base.med===o.med&&base.care===o.care)out.notes.push(label+' '+o.count+'건 · 병원비와 간병비 각각 일치')
      else out.issues.push(label+' 차이 · 병원비 '+money(o.med-base.med)+' / 간병비 '+money(o.care-base.care)+' · 수납일과 실제 입금일을 확인하세요.')
    }
  }
  const money=n=>Number.isFinite(n)?n.toLocaleString('ko-KR')+'원':'미확인'
  function fees(out,wb,peer,ym){
    out.active=true
    const result=FormDrivers.fees({wb,kind:'feeTotal',ym,sources:{feeDetail:[peer]},
      value:(n,a)=>wb.Sheets[n]?.[a]?.v,cell:()=>({})})
    out.issues.push(...result.issues)
    out.notes.push(...result.stats.slice(0,3).map(([label,n,u])=>label+' '+n+(n==='확인 필요'?'':u)))
    out.notes.push(...(result.reconciliation||[]),...(result.auditNotes||[]))
    if(result.repairPlan?.labels.length)out.repairs=result.repairPlan.labels
    if(!result.stats.length&&!result.issues.length)out.issues.push('총괄표와 점포별 명세서의 양식을 확인하세요.')
  }
  function spending(out,wb,ledger,job){
    const {day,g}=job,possible=[],{date,postings,vendor}=DaySales
    if(ledger&&[1,3].includes(g)){
      for(const t of postings(ledger,day,g)||[])if(t.type==='매입')possible.push({n:t.amount,words:t.names})
    }else if(ledger&&g===2){
      const tabs=ledger.SheetNames.filter((n,i)=>visible(ledger,n,i)&&date(ledger.Sheets[n].D3?.v,ledger)===day)
      if(tabs.length===1){
        const s=ledger.Sheets[tabs[0]]
        for(const a of Object.keys(s)){
          if(!/^G\d+$/.test(a)||!at(s,'A'+a.slice(1)).includes('예금지출'))continue
          const range=clean(s[a].f).replaceAll('$','').match(/^SUM\(G(\d+):G(\d+)\)$/i)
          if(!range||+range[2]>=+a.slice(1)||+range[2]>10000||at(s,'D'+(+range[1]-1))!=='업체명')continue
          for(let r=+range[1];r<=+range[2];r++){
            const amount=s['G'+r]
            if(!amount||amount.f||amount.F||amount.t==='e'||!Number.isSafeInteger(amount.v))continue
            possible.push({n:amount.v,words:[vendor(s['D'+r]?.v)]})
          }
        }
      }
    }
    let matched=0,count=0
    for(const [i,n] of wb.SheetNames.entries()){
      if(!visible(wb,n,i))continue
      const s=wb.Sheets[n]
      const card=at(s,'B1')==='카드번호'&&at(s,'E1')==='이용일자'&&at(s,'F1')==='청구금액'
      if(!card&&!['3','4'].some(r=>at(s,'B'+r)==='지출일'&&at(s,'C'+r)==='거래처'&&at(s,'E'+r)==='금액'))continue
      for(const a of Object.keys(s)){
        if(!(card?/^E\d+$/:/^B\d+$/).test(a)||date(s[a]?.v,wb)!==day)continue
        const r=a.slice(1),p=vendor(s[(card?'G':'C')+r]?.v),amount=s[(card?'F':'E')+r],v=amount?.v
        if(!p&&v==null)continue
        count++
        if(!Number.isSafeInteger(v)||amount.f||amount.F||amount.t==='e')continue
        const found=possible.filter(x=>x.n===v&&p&&x.words.includes(p))
        if(found.length===1){matched++;possible.splice(possible.indexOf(found[0]),1)}
      }
    }
    if(!count)return
    out.active=true
    out.evidence=true
    out.notes.push('날짜·거래처·금액 일치 '+matched+' / '+count+'건')
    if(matched<count)out.issues.push('지출 명세를 확인하세요. 이용일과 실제 출금일이 다를 수 있습니다.')
  }
  function verify(job,wb,ledger,peer){
    const {day,k,g,checks=[],audit={},office}=job
    const out={active:false,notes:[],issues:[]}
    if(checks.length){
      const bad=[]
      for(const {sheet,addr,raw,formula} of checks){
        const s=wb.Sheets[sheet],c=s?.[addr]
        if(!s||!visible(wb,sheet,wb.SheetNames.indexOf(sheet))||(c?.v??'')!==(raw??'')||
          (formula?formula!==c?.f:c?.f||c?.F)||c?.t==='e')bad.push(addr)
      }
      out.active=true
      if(bad.length)out.issues.push('저장한 연동값과 다른 칸 '+bad.length+'개 · '+bad.slice(0,6).join(', '))
      else out.notes.push('저장한 연동값 '+checks.length+'칸 일치')
    }
    if([1,3].includes(g)){
      for(const [key,mod,title] of [['bank',DayBank,'통장'],['sales',DaySales,'매입매출']]){
        if(!audit[key])continue
        const r=mod.check(wb,ledger,day,g)
        if(!r?.recognized){out.issues.push(title+' 양식을 읽지 못했습니다.');continue}
        if(!r.active)continue
        out.active=out.evidence=true
        if(key==='bank'){
          out.accountRows=r.accountRows
          out.external=!!r.accountRows.length
        }
        out.notes.push(title+' 대조 '+r.matched+' / '+r.count+'건 일치',...r.notes)
        out.issues.push(...r.issues)
      }
      for(const [key,mod] of [['journal',self.DayLedgers],['approval',self.DayApproval]]){
        if(!audit[key])continue
        const r=mod.check(wb,ledger,day,g,job.yearHint)
        if(!r?.active&&!r?.issues?.length)continue
        out.active=out.evidence=true
        if(key==='approval')out.notes.push('당일 작성분과 지출 대조 '+r.matched+' / '+r.count+'건 일치')
        out.notes.push(...r.notes)
        out.issues.push(...r.issues)
      }
    }
    if(g===2&&['bank','cash','receipt'].includes(k))evidence(out,k,wb,day,office)
    if(k==='feeTotal'&&peer)fees(out,wb,peer,job.ym)
    if(audit.expense||audit.card)spending(out,wb,ledger,job)
    return out
  }
  self.DayFacts={index,verify}
})()
