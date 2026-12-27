// Review and writeback are separate. Only a user-confirmed proposal may
// reach a connected workbook, and only when both original hashes still match.
const FlowReview=(()=>{
  const amount=v=>Number.isFinite(v)?v.toLocaleString('ko-KR')+'원':'확인 필요'
  const doc=(books,ym,k)=>books.filter(b=>b.g===2&&b.k===k&&b.records.some(r=>r.date.startsWith(ym)))
  function index(list,ym){
    const map=new Map()
    for(const b of list)for(const r of b.records)if(r.date.startsWith(ym))map.set(r.date,map.has(r.date)?null:r)
    return map
  }
  function analyze(s,r){
    const {ym,g}=r
    if(g!==2)return {missing:r.issues.some(x=>x.includes('장부 없음')),rows:[]}
    const src=doc(s.books,ym,'ledger'),dest=doc(s.books,ym,'monthly'),reports=doc(s.books,ym,'report')
    const ledger=index(src,ym),office=index(reports,ym)
    const monthly=dest.length===1?dest[0].records.find(x=>x.date===ym):null
    const days=new Map((monthly?.days||[]).map(x=>[x.date,x]))
    const rows=[]
    let recover=false
    for(const d of [...new Set([...ledger.keys(),...days.keys(),...office.keys()])].sort()){
      if(d>today)continue
      const a=ledger.get(d),b=office.get(d),m=days.get(d)
      const same=a&&m&&[a.income,a.expense].every(Number.isFinite)&&a.income===m.income&&a.expense===m.expense
      const brief=a&&b&&b.income===a.income&&b.expense===a.expense
      const blank=monthly&&!m&&a&&(a.income||a.expense)
      if(blank)recover=true
      if(!a&&off(d)&&!m&&b?.income===0&&b.expense===0)continue
      if(!a||!b||blank||!same&&m||!brief||a.issues?.length||b.issues?.length){
        const label=!a?'원장 미확인':blank?'월간 빈 날짜':!b?same?'보고서 미확인 · 원장과 월간 일치':'보고서 미확인':same?'원장과 월간 일치':!m?'월간 내역 확인':'금액 비교'
        rows.push({d,a,b,m,label})
      }
    }
    return {rows,missing:!ledger.size||!reports.length||!monthly||rows.some(x=>!x.a||!x.b),source:src.length===1?src[0]:null,
      target:dest.length===1?dest[0]:null,recover:!!(recover&&src.length===1&&dest.length===1&&!monthly.issues.length)}
  }
  function detail(s,r){
    const {rows,recover,missing}=analyze(s,r)
    const amt=x=>x?`${amount(x.income)} / ${amount(x.expense)}`:'기록 미확인'
    const tags=[missing?'파일·시트 확인':'',r.issues.some(i=>/다름|확인 필요|불일치|다른 달|날짜|대체|장부 이월/.test(i))?'날짜·금액 확인':'',
      r.advice.length?'자동 대조 근거':'',recover?'빈 날짜 복원 가능':''].filter(Boolean)
    const badges=tags.map(t=>`<span>${t}</span>`).join('')
    const label=r.g===2?'경리일보와 두 문서의 날짜·금액을 비교하세요. 수납일과 입금일이 다르면 아래의 자동 대조 근거도 확인하세요.':
      missing?'연결 폴더에서 이달 시트를 찾지 못했습니다. 거래가 없었는지, 별도 파일이 있는지 확인하세요.':'전월 마감과 이번 달 기초 잔액, 거래 날짜를 원본과 확인하세요.'
    return `<div class="review-tags">${badges}</div>${r.issues.length?`<p>${label}</p>`:''}
      ${rows.length?`<details class="review-days"><summary>날짜별 금액 대조 · ${rows.length}일</summary>
      <p>수입 / 지출 순서입니다. 보고서를 찾지 못한 날은 경리일보와 월간 자료를 나란히 표시합니다. 날짜별 자료를 못 찾았다면 아래 연결 장부에서 해당 시트를 확인하세요.</p>
      ${rows.map(x=>`<div><strong>${esc(x.d)} · ${esc(x.label)}</strong><span>경리일보　${amt(x.a)}</span><span>일일보고서　${amt(x.b)}</span><span>월간 내역　${amt(x.m)}</span></div>`).join('')}</details>`:''}
      ${recover?`<button class="primary" data-restore="${r.ym}">경리일보에서 월간 빈 날짜 복원</button>`:''}`
  }
  function run(job){
    const w=new Worker('flow-worker.js')
    return new Promise((resolve,reject)=>{
      const fail=()=>reject(Error('복원 확인 중 오류가 발생했습니다. 원본 파일을 확인하세요.'))
      const timer=setTimeout(()=>{w.terminate();fail()},120000)
      w.onmessage=({data})=>{clearTimeout(timer);w.terminate();if(data.error)fail();else resolve(data.result)}
      w.onerror=()=>{clearTimeout(timer);w.terminate();fail()}
      w.postMessage(job)
    })
  }
  async function recover(s,ym){
    const line=s.lines.find(r=>r.ym===ym&&r.g===2)
    const {source,target,recover}=analyze(s,line)
    if(!recover)throw Error('원장과 월간 파일이 한 개씩 연결되어 있는지 확인하세요.')
    return navigator.locks.request('ckpark-flow-'+target.id,async()=>{
      const src=await ExcelLinks.read(source.id),dest=await ExcelLinks.read(target.id)
      if(!src.rootName||src.rootName!==dest.rootName||src.hash!==source.hash||dest.hash!==target.hash||
         !/\.xlsx$/i.test(dest.name)||await dest.handle.isSameEntry(src.handle))
        throw Error('연결 폴더와 원본 XLSX 파일을 다시 대조하세요.')
      const plan=await run({kind:'repair',file:dest.file,ledger:src.file,ym,until:today})
      if(!plan?.edits?.length)return '변경 없음 · 기존 자료와 충돌하거나 분류 근거가 부족합니다.'
      const blob=await FormExport.create(dest.file,plan)
      if(!await run({kind:'verify',file:blob,plan}))throw Error('복원 후 금액 검증 실패 · 기존 파일을 유지했습니다.')
      const hash=Array.from(new Uint8Array(await crypto.subtle.digest('SHA-256',await blob.arrayBuffer())),x=>x.toString(16).padStart(2,'0')).join('')
      const history=[],next=[],rollback=[]
      for(const d of plan.days){
        const key='flow:history:'+target.id+':'+d.date,prev=await SheetStore.get(key)
        if(prev?.pending||Object.keys(prev?.records||{}).length)throw Error(d.date+' 자동 입력 기록과 충돌합니다. 기존 금액과 백업을 확인하세요.')
        const pending={flow:true,sourceId:src.id,hash,records:d.records}
        const before={flow:true,records:{},...prev,hash:dest.hash}
        history.push([key,{flow:true,before,pending}]);next.push([key,pending]);rollback.push([key,before])
      }
      const held=plan.days.filter(t=>t.remaining)
      const note=`${plan.days.length}일분 · ${plan.edits.length}칸`+(held.length?`\n일부 수입 분류 보류 · ${held.map(t=>t.date).join(', ')}`:'')
      if(!confirm(`${src.name} → ${dest.name}\n${note}\n\n${plan.days.map(t=>+t.date.slice(-2)).join(', ')}일의 확인된 빈칸을 채울까요?\n저장 전에 사본을 백업합니다. 기존 거래와 수식은 유지됩니다.`))return '복원 취소 · 원본 유지'
      for(const file of [src,dest]){
        const live=ExcelLinks.rows.get(file.id)
        if(!live||live.missing||live.hash!==file.hash||live.g!==2||live.k!==file.k||(await ExcelDisk.snapshot(file.handle)).hash!==file.hash)
          throw Error('원본이 변경되었습니다. 다시 대조하세요.')
      }
      await SheetStore.commit(history)
      try{
        const written=await ExcelLinks.write(dest.id,dest.hash,blob,plan.days.at(-1).date,dest.refs)
        if(written.hash!==hash)throw Error('저장된 파일을 확인하세요.')
        await SheetStore.commit(next)
      }catch(err){
        const current=await ExcelDisk.snapshot(dest.handle).catch(()=>null)
        if(current?.hash===dest.hash)await SheetStore.commit(rollback)
        throw err
      }
      return '월간 빈 날짜 복원 완료 · '+note
    })
  }
  return {analyze,detail,recover}
})()
