// Only the five supported, date-verified books may seed a separate period.
// Never save an in-progress rollover back into its source workbook.
const NextBooks=(()=>{
  const definitions=[[2,'ledger','경리일보'],[2,'report','총무과 일일보고서'],[2,'monthly','수입지출내역'],[1,'ledger','경리일보'],[3,'ledger','경리일보']]
  const belongs=(r,ym)=>Array.isArray(r.flowMonths)?r.flowMonths.includes(ym):r.ym===ym
  function name(g,k,ym){
    const title=definitions.find(([site,kind])=>site===g&&kind===k)?.[2]
    if(!title)throw Error('지원하지 않는 장부입니다.')
    return ['','상가','병원','아키디컬'][g]+' '+title+'('+(g===2?ym.replace('-','.'):ym.slice(0,4))+').xlsx'
  }
  function plan(ym){
    const next=month(ym,1).slice(0,7)
    const rows=[...ExcelLinks.rows.values()].filter(r=>r.handle&&!r.missing&&r.rootName)
    return definitions.map(([g,k,title])=>{
      const list=rows.filter(r=>r.g===g&&r.k===k)
      const current=list.filter(r=>belongs(r,ym)),dest=list.filter(r=>belongs(r,next))
      const src=current.length===1?current[0]:null
      let reason=''
      if(dest.length)reason=dest.length>1?'대상 장부 중복 확인':'기존 장부 유지'
      else if(!src)reason=current.length?'기준 장부 중복 확인':'기준 장부 없음'
      else if(!src.checked||src.error||!src.dir||!/\.xlsx$/i.test(src.name))reason='원본 XLSX 확인'
      else if(g!==2&&next.slice(-2)!=='01')reason='같은 파일에 새 월 시트 사용'
      return {g,k,title,src,reason,name:name(g,k,next)}
    })
  }
  async function create(src,day){
    const ym=day.slice(0,7)
    if(src.k==='monthly')return MonthTemplate.create(src.file,ym)
    const prev=month(day,-1).slice(0,7)
    const inspect=file=>SheetStore.run({action:'period',file,kind:src.k,g:src.g})
    const prior=(await inspect(src.file)).at(-1)
    if(!prior?.date.startsWith(prev)||src.g===2&&prior.date<before(add(month(day),-1)))
      throw Error('직전 영업일 또는 월말 시트를 먼저 확인하세요.')
    if(src.k==='ledger'&&(!Number.isFinite(prior.closing)||prior.issues.some(x=>/다른 달|날짜 미확인|마감 잔액 불일치|합계 불일치|명세 금액/.test(x))))
      throw Error('직전 장부 합계와 잔액을 확인한 뒤 이월하세요.')
    const grid=new FormGrid(document.createElement('div'))
    try{
      grid.input={file:src.file,kind:src.k,code:src.k,g:src.g,day,refs:[],linkId:src.id,path:src.path,diskHash:src.hash,refIds:[]}
      grid.model=await grid.request(grid.input)
      grid.sheet=grid.model.sheet
      if(!grid.model.copyTo||grid.model.paper?.damaged)throw Error('이월할 양식과 날짜를 확인하세요.')
      await grid.prepareCopy()
      const blob=await FormExport.create(src.file,{...grid.changes(),standalone:true})
      const records=await inspect(new File([blob],name(src.g,src.k,ym)))
      const first=records[0]
      if(records.length!==1||first.date!==(src.g===2?day:ym)||first.income!==0||first.expense!==0)
        throw Error('새 장부의 날짜 또는 빈 명세 검증에 실패했습니다.')
      if(src.k==='ledger'&&(first.opening!==prior.closing||first.closing!==prior.closing))
        throw Error('새 장부의 이월 잔액이 직전 마감과 다릅니다.')
      return blob
    }finally{grid.dispose()}
  }
  async function folder(src,ym){
    const parts=src.path.split('/').slice(0,-1),prev=month(ym,-1).slice(0,4),year=ym.slice(0,4)
    if(prev===year||!parts.some(n=>n===prev||n===prev+'년'))return {dir:src.dir,prefix:parts}
    const root=await ExcelFolder.root()
    if(!root||root.name!==src.rootName)throw Error('연결 폴더를 확인하세요.')
    let old=root,dir=root
    for(const n of parts)old=await old.getDirectoryHandle(n)
    if(!await old.isSameEntry(src.dir))throw Error('기준 폴더가 바뀌었습니다.')
    const prefix=parts.map(n=>n===prev||n===prev+'년'?year+n.slice(4):n)
    for(const n of prefix)dir=await dir.getDirectoryHandle(n,{create:true})
    return {dir,prefix}
  }
  return {belongs,plan,name,create,folder}
})()
