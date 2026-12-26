// Only this small, typed index is shared. Original files and comparisons live in excel-store.js.
const SheetPlan = (() => {
  const kinds = {
    bank:'통장 입금내역',receipt:'병원비 입금내역',cash:'현금수입',careWork:'간병근무현황',carePay:'간병비 지급내역',
    staff:'입퇴사자',attendance:'근태·출퇴근',payroll:'급여대장·명세서',transfer:'급여 이체명단',
    tax:'원천세',insurance:'4대보험',pension:'퇴직연금',ledger:'경리일보',report:'일일보고서',card:'법인카드',
    feeTotal:'관리비 총괄표',feeDetail:'점포별 명세서',expense:'지출결의서',monthly:'수입지출내역',
    sales:'매입매출',manual:'인수인계',other:'기타 자료'
  }
  // Month is the period the source describes. Offset is the payment month.
  const profiles = {
    deposits:['입금 대조',['bank','receipt','cash']],
    wages:['급여 지급',['attendance','payroll','transfer'],1,1,/급여.*(입금|이체|지급)/],
    care:['간병비 정산',['careWork','carePay'],10,1,/간병비(?!.*(자료|준비|검토))/],
    withholding:['원천세',['tax','payroll'],10,1,/원천세/],
    insurance:['4대보험',['insurance'],10,0,/보험/],
    pension:['퇴직연금',['pension'],5,0,/퇴직연금/],
    fees:['관리비 청구',['feeTotal','feeDetail'],25,0,/관리비/],
    card:['카드 결제',['card'],23,0,/카드/],
    expense:['지출결의',['expense'],25,0,/지출결의/],
    daily:['일일 마감',['ledger','report']],
    closing:['월 마감',['monthly','ledger']],
    sales:['회계 자료',['sales']],
    staff:['인사 변동',['staff']],
    manual:['인수인계',['manual']],
    other:['기타 자료',['other']]
  }
  const codeFor = k => Object.keys(profiles).find(code=>profiles[code][1].includes(k)) || 'other'
  const keyFor = r => `${r.ym}:${r.g}:${codeFor(r.k)}`
  const split = key => {const [ym,g,code]=key.split(':');return {ym,g:+g,code}}
  function defaults(key,day=selected) {
    const {ym,code,g}=split(key)
    const [,kinds,n,offset]=profiles[code]
    const first=ym+'-01', last=add(month(first,1),-1)
    const needs=code==='daily'&&g!==2 ? ['ledger'] : [...kinds]
    const due=n && !(ym==='9998-12' && offset) ? add(month(first,offset),n-1) : ''
    return {day:day.slice(0,7)===ym?day:day<first?first:last,due,needs}
  }
  function records(ym,g) {
    return Object.entries(db.excel||{}).filter(([,x])=>x.ym===ym && x.g===g)
      .map(([id,x])=>({...x,id})).sort((a,b)=>b.at-a.at||b.id.localeCompare(a.id))
  }
  function inspect(key) {
    const {ym,g,code}=split(key), plan=db.xplan[key], [name]=profiles[code]
    const docs=records(ym,g),bucket=ym+':'+g
    const missing=plan.needs.filter(k=>!docs.some(r=>r.k===k))
    const review=plan.needs.filter(k=>docs.some(r=>r.k===k&&r.s==='review'))
    const sources=['bank','receipt','cash'].map(k=>docs.find(r=>r.k===k)?.id||'')
    const pair=code==='deposits' && !!sources[1] && !!(sources[0]||sources[2])
    const previous=db.xmatch?.[bucket]
    const result=pair && previous?.src.join()===sources.join()?previous:null
    const checks=[]
    if(missing.length)checks.push('미등록 · '+missing.map(k=>kinds[k]).join(', '))
    if(review.length)checks.push('검토 · '+review.map(k=>kinds[k]).join(', '))
    if(code==='deposits'){
      if(!pair)checks.push('원장과 병원비 장부 필요')
      else if(!result)checks.push('대조 대기')
      else if(result.s==='fail')checks.push('기간·양식 확인')
      else if(result.s==='review')checks.push('대조 결과 확인')
    }
    return {key,ym,g,code,name,plan,docs,bucket,sources,pair,result,missing,review,checks,ok:!checks.length}
  }
  function attach(out,put,center) {
    for(const [key,p] of Object.entries(db.xplan||{})) {
      if(p.hidden)continue
      // Keep a bounded calendar window, including prep that crosses month/year boundaries.
      if([p.day,p.due].every(d=>!d||d<month(center,-2)||d>=month(center,3)))continue
      const a=inspect(key)
      const id='xc:'+key
      const label=a.checks.join(' / ')||'자료 확인 완료'
      const title=a.name+(a.code==='deposits'?'':' 자료 확인')
      const done=a.ok
      out.push({id,key:id,g:a.g,raw:p.day,d:p.day,type:'엑셀',title,note:a.ym+' · '+label,
        a:false,steps:['자료 확인'],days:[p.day],next:p.day,p:+done,done,checkKey:key})
      if(!p.due)continue
      const pattern=profiles[a.code][4]
      const existing=out.find(t=>t.a&&t.type!=='엑셀'&&t.g===a.g&&t.raw===p.due&&pattern?.test(t.title))
      if(existing) {
        existing.sheetKeys=[...(existing.sheetKeys||[]),key]
      } else {
        const keyId='xa:'+key
        put({id:keyId,key:keyId,g:a.g,raw:p.due,type:'엑셀',title:a.name+' 결재',a:true,sheetKeys:[key]})
      }
    }
  }
  function summary(t){
    return (t.sheetKeys||[]).map(key=>{
      const a=inspect(key)
      return a.ok?'엑셀 준비 완료':a.checks.join(' / ')
    }).join(' · ')
  }
  return {kinds,profiles,codeFor,keyFor,split,defaults,records,inspect,attach,summary}
})()
