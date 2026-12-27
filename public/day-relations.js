// Private, day-scoped verification of all save paths, independent of the
// most recent editor and its lastDay. Values never enter the calendar API.
const DayRelations=(()=>{
  const prefix=day=>'flow:day-links:'+day+':'
  const fields=(a=[],b=[])=>[...new Map([...a,...b].map(e=>[JSON.stringify([e.sheet,e.addr]),e])).values()]
  function doc(r){return {id:r.id,g:r.g,k:r.k,root:r.rootName}}
  async function record(day,id,state,traces){
    const source=ExcelLinks.rows.get(id)
    if(!source)return
    const key=prefix(day)+id
    const old=await SheetStore.get(key)
    const saved=new Map((old?.files||[]).map(f=>[f.id,f]))
    for(const [dest,hit] of traces){
      const r=ExcelLinks.rows.get(dest)
      if(!r)continue
      const prev=saved.get(dest)
      const checks=fields(prev?.checks,hit.checks)
      saved.set(dest,{...doc(r),hash:hit.hash,checks,from:hit.from||prev?.from})
    }
    const holds=state.results.filter(x=>x.issues?.length).map(x=>({id:x.id,issues:x.issues,k:x.k}))
    const result={flow:true,...doc(source),pending:!!(state.pending||state.jobs.length),files:[...saved.values()],holds}
    await SheetStore.commit([[key,result]])
  }
  const snapshot=(day,id)=>SheetStore.get(prefix(day)+id)
  async function undo(day,id,failed,before){
    const key=prefix(day)+id
    const prev=await SheetStore.get(key)
    if(!prev)return
    if(failed){prev.pending=true;await SheetStore.commit([[key,prev]])}
    else if(before)await SheetStore.commit([[key,before]])
    else await SheetStore.commit([],[key])
  }
  const name=r=>SheetPlan.kinds[r.k]||'연관 문서'
  const sameFolder=(r,b)=>!b?.src||r.rootName===b.src.rootName
  const pathOf=r=>(r.path||'').split('/').slice(0,-1).join('/')
  async function audit(day,base,progress,cancelled){
    const ym=day.slice(0,7)
    const rows=[...ExcelLinks.rows.values()].filter(r=>r.handle&&!r.missing&&[0,1,2,3].includes(r.g))
    const active=new Map(rows.map(r=>[r.id,r]))
    const results=new Map(),core=new Map(base.filter(b=>b.src).map(b=>[b.src.id,b]))
    const ledger=g=>base.find(b=>b.g===g&&b.k==='ledger')
    const receipts=await SheetStore.prefix(prefix(day))
    const jobs=new Map(),scanned=new Map(),anchors=new Set(core.keys())
    function flag(r,title,issue){
      const key=r.id||title
      const fact=core.get(key)||results.get(key)||{extra:true,g:r.g??0,k:r.k,src:active.get(key),title,issues:[],notes:[]}
      if(!core.has(key))results.set(key,fact)
      if(issue&&!fact.issues.includes(issue))fact.issues.push(issue)
      return fact
    }
    const task=r=>{
      if(!jobs.has(r.id))jobs.set(r.id,{r,checks:[],audit:r.relations?.audit||{}})
      return jobs.get(r.id)
    }
    if(ExcelLinks.indexing||ExcelFolder.state().busy)flag({g:0},'폴더 분류 중','폴더 분류가 끝나면 다시 점검하세요.')
    const bySource=new Set(receipts.map(t=>t.id))
    for(const t of receipts){
      const r=active.get(t.id)
      if(!r||t.root!==r.rootName||t.g!==r.g){flag(t,name(t),'선택일에 사용한 파일이 현재 폴더에 없습니다.');continue}
      anchors.add(t.id)
      if(t.pending)flag(r,name(r),'연관 문서 반영이 끝나지 않았습니다. 원본의 연관 문서에서 확인하세요.')
      for(const h of t.holds){
        const row=active.get(h.id)||r
        for(const msg of h.issues)flag(row,name(row),msg)
      }
      for(const f of t.files){
        const row=active.get(f.id)
        if(!row||row.g!==t.g||row.rootName!==t.root||row.k!==f.k){flag(f,name(f),'연동한 파일을 찾지 못했습니다. 폴더와 파일 종류를 확인하세요.');continue}
        anchors.add(f.id)
        const job=task(row)
        job.checks=fields(job.checks,f.checks)
        job.hash=f.hash
        job.from=f.from||job.from
      }
    }
    for(const r of rows){
      if(r.lastDay===day){
        anchors.add(r.id)
        if(!bySource.has(r.id)){
          const saved=await SheetStore.get('flow:related:'+r.id)
          const prior=saved?.day&&saved.day!==day?null:saved
          if(prior?.jobs?.length||prior?.pending)flag(r,name(r),'자동 반영이 보류되어 있습니다.')
          for(const t of prior?.results||[]){
            const dest=active.get(t.id)
            if(!dest){if(t.id||t.issues?.length)flag(r,name(r),'연결 파일과 이전 반영 상태를 확인하세요.');continue}
            if(dest.g!==r.g||dest.rootName!==r.rootName){flag(r,name(r),'이전 연결의 사업장과 폴더를 확인하세요.');continue}
            const job=task(dest)
            job.from=r.id
            if(!job.checks.length){
              const cells=await SheetStore.get('flow:cells:'+dest.id)
              for(const [addr,cell] of Object.entries(cells?.records||{}))if(cell.sourceId===r.id){
                const [sheet,a]=JSON.parse(addr)
                job.checks.push({sheet,addr:a,raw:cell.raw})
              }
            }
            for(const msg of t.issues||[])flag(dest,name(dest),msg)
          }
        }
      }
      const a=r.relations?.audit
      if(!sameFolder(r,ledger(r.g)))continue
      const evidence=r.g===2&&['bank','receipt','cash'].includes(r.k)&&/현금수입|통장입금내역|병원비입금/.test(r.name.replace(/\s/g,''))
      if(!core.has(r.id)&&(a?.bank||a?.sales||a?.expense||a?.card||a?.journal||a?.approval||evidence))task(r).evidence=true
    }
    // Only explicit payment or reporting dates (or today's edits) trigger
    // this comparison. The file name may be a month ahead of the pay period.
    const payroll=rows.flatMap(r=>(r.relations?.payroll||[]).map(p=>({...p,r})))
    const periods=new Set(payroll.filter(p=>p.date===day||p.type==='pay'&&anchors.has(p.r.id)).map(p=>JSON.stringify([p.r.rootName,p.r.g,p.ym])))
    for(const key of periods){
      const [root,g,month]=JSON.parse(key)
      if(!g)continue
      const linked=payroll.filter(p=>p.ym===month&&p.r.g===g&&p.r.rootName===root)
      const taxes=[...new Set(linked.filter(p=>p.type==='tax').map(p=>p.r))]
      const all=linked.filter(p=>p.type==='pay')
      const pays=all.filter(p=>p.date===day||anchors.has(p.r.id)||linked.some(t=>t.type==='tax'&&t.date===day))
      if(!pays.length)for(const r of taxes)flag(r,'근로소득 원천세','해당 귀속월의 급여대장을 찾지 못했습니다.')
      for(const p of pays){
        const job=task(p.r)
        if(job.payMonth&&job.payMonth!==month){flag(p.r,name(p.r),'같은 파일에 여러 귀속월이 있습니다. 급여대장을 확인하세요.');continue}
        job.payMonth=month
        job.taxes=taxes
        anchors.add(p.r.id)
        for(const r of taxes)anchors.add(r.id)
      }
    }
    const fees=rows.filter(r=>r.g===1&&['feeTotal','feeDetail'].includes(r.k)&&sameFolder(r,ledger(1)))
    const feeMonths=new Set([ym,...fees.filter(r=>anchors.has(r.id)).map(r=>r.ym)])
    for(const r of fees.filter(r=>feeMonths.has(r.ym))){
      const peers=fees.filter(t=>t.ym===r.ym&&t.k!==r.k&&pathOf(t)===pathOf(r))
      if(peers.length!==1){flag(r,name(r),peers.length?'같은 달 상대 양식이 여러 개입니다.':'같은 폴더에 해당 월의 짝이 되는 양식이 없습니다.');continue}
      if(r.k==='feeTotal'){
        if(fees.some(t=>t!==r&&t.ym===r.ym&&t.k===r.k&&pathOf(t)===pathOf(r))){
          flag(r,name(r),'같은 폴더에 해당 월의 총괄표가 여러 개입니다. 청구에 사용할 한 쌍을 확인하세요.')
          continue
        }
        const job=task(r)
        job.peer=peers[0];job.fee=true
        anchors.add(r.id);anchors.add(job.peer.id)
      }
    }
    // A stored reference to a particular file is stronger evidence than
    // a matching name. Never silently replace a missing file with a candidate.
    for(const id of anchors){
      const r=active.get(id)
      if(!r)continue
      for(const ref of r.refs||[]){
        const peer=active.get(ref)
        if(!peer){flag(r,name(r),'저장할 때 사용한 참고 자료가 현재 폴더에 없습니다.');continue}
        if(peer.rootName!==r.rootName||peer.g!==r.g){flag(r,name(r),'참고 자료의 사업장과 폴더를 확인하세요.');continue}
        if(!core.has(ref))task(peer).ref=true
      }
    }
    const reads=new Map()
    const read=r=>{
      if(core.has(r.id))return core.get(r.id).src
      if(!reads.has(r.id))reads.set(r.id,ExcelLinks.read(r.id))
      return reads.get(r.id)
    }
    let i=0
    const client=ExcelLinks.workerPool()
    try{
      for(const job of jobs.values()){
        if(cancelled())return []
        const {r,audit,checks,peer}=job
        progress('연관 문서 확인 중 · '+(++i)+' / '+jobs.size)
        const label=job.payMonth?'급여대장 ↔ 근로소득 원천세':peer?'관리비 총괄표 ↔ 점포별 명세서':audit.bank?'통장 입출금':audit.sales?'매입매출 전표':audit.approval?'지출품의·결의서':audit.journal?'거래 원장':name(r)
        try{
          if(!r.checked||r.error)throw Error()
          const {g,k,ym:period}=r
          const src=await read(r)
          const b=ledger(r.g)
          if(src.g!==g||src.k!==k||src.ym!==period||Object.keys(audit).some(a=>!src.relations?.audit?.[a]))throw Error()
          const linked=peer&&await read(peer)
          if(peer&&(linked.g!==g||linked.k!=='feeDetail'||linked.ym!==period))throw Error()
          const taxFiles=[]
          for(const t of job.taxes||[]){
            const x=await read(t)
            if(x.g!==g||x.rootName!==src.rootName)throw Error()
            taxFiles.push(x.file)
          }
          const years=[...new Set((src.path||'').match(/(?:19|20|21)\d\d/g))]
          const result=await client.run({action:'day',file:src.file,k:src.k,g:src.g,ym:src.ym,day,checks,audit,yearHint:years.length===1?years[0]:undefined,
            ledger:(audit.bank||audit.sales||audit.card||audit.expense||audit.approval||audit.journal)?b?.src?.file:undefined,
            ledgerHash:b?.src?.hash,payMonth:job.payMonth,taxFiles,
            office:b?.value?.office,peer:linked?.file})
          if(job.evidence){
            const stats=scanned.get(r.g)||{seen:0,active:0,external:0,files:[],accounts:new Set()}
            stats.seen++
            if(result.evidence)stats.active++
            else stats.files.push(r.path||r.name)
            if(result.external)stats.external++
            if(result.cashSeen)stats.cash=true
            if(result.depositSeen)stats.deposit=true
            for(const row of result.accountRows||[]){
              if(stats.accounts.has(row))result.issues.push('경리일보 '+row+'행 계좌의 당일 통장이 여러 파일에 있습니다. 중복·분할 여부를 확인하세요.')
              stats.accounts.add(row)
            }
            scanned.set(r.g,stats)
          }
          if(!result.active&&!result.issues.length&&!job.from&&!peer&&!job.ref)continue
          const fact=flag(src,label)
          fact.notes.push(...result.notes)
          fact.issues.push(...result.issues)
          if(job.from&&!checks.length){
            if(!job.hash||job.hash!==src.hash)fact.issues.push('반영 후 파일이 바뀌어 연동값을 확인할 수 없습니다.')
            else fact.notes.push('연동 확인 후 파일 변경 없음')
          }
          if(job.ref&&!result.active)fact.notes.push('참고 자료 · 파일 열기 확인, 대조할 선택일 항목 없음')
          if(!core.has(r.id)){
            fact.src=src;fact.peer=linked
            if(linked&&result.repairs&&[src,linked].every(x=>/\.xlsx$/i.test(x.name)))fact.repairs=result.repairs
            fact.taxes=job.taxes
            if(peer)fact.openDay=src.ym===ym?day:src.ym+'-01'
          }
        }catch{flag(r,label,'대조할 파일을 읽지 못했습니다. 폴더 권한과 양식을 확인하세요.')}
      }
    }finally{client.close()}
    for(const b of base.filter(b=>b.k==='ledger'&&b.src)){
      const stats=scanned.get(b.g)
      b.unused=stats?.files
      b.external=!!stats?.external
      b.notes.push(stats?('증빙·원장 '+stats.seen+'개 조회 · 선택일 대상 '+stats.active+'개'):'같은 폴더에서 대조 가능한 통장·전표를 찾지 못했습니다.')
      const uncovered=(b.value?.accounts||[]).filter(a=>(a.income||a.expense||a.moveIn||a.moveOut)&&!stats?.accounts.has(a.row))
      if(uncovered.length){
        b.external=false
        b.notes.push('당일 통장 내역 미확인 · 경리일보 계좌 '+uncovered.map(a=>a.row+'행').join(', '))
      }
      const office=b.value?.office
      if(office&&((office.bank||office.care)&&!stats?.deposit||office.cash?.some(t=>t.date===day&&(t.med||t.care))&&!stats?.cash))b.external=false
      if(!b.external)b.notes.push('선택일 통장·수납 대조 미확인 · 해당일 내역이 있는 파일을 폴더에 넣고 새로고침하세요.')
    }
    return [...results.values()]
  }
  return {audit,record,undo,snapshot}
})()
