// Reconcile only unchanged, unique composite record keys and shared fields.
;(()=>{
  'use strict'
  const keys=[
    ['승인번호','이용일자','가맹점명'],['승인번호','거래일자','가맹점명'],
    ['전표번호','거래일자','거래처명'],['전표번호','일자','거래처'],
    ['사번','성명','귀속월'],['사원번호','성명','지급월'],['사원번호','성명','근무일자'],
    ['거래번호','거래일자','적요'],['접수번호','접수일자','제목'],
    ['거래처코드','품목코드','거래일자'],['동','호수','부과월']
  ]
  const canShare=/^(?:금액|단가|수량|공급가액|세액|부가세|이용금액|청구금액|승인금액|결제금액|사용내역|사용부서|계정과목|사용량|연장근무시간|기본급|상여금|식대|지급총액|공제합계|실지급액|근무일수|출근시간|퇴근시간|전기료|수도료|관리비)$/
  const header=v=>v.normalize('NFKC').replace(/\s+/g,'').replace(/\(원\)$/,'')
  function tables(ws){
    const rows=new Map(),list=[]
    for(const a in ws){
      if(!/^[A-Z]{1,3}[1-9]\d?$/.test(a)||typeof ws[a]?.v!=='string'||ws[a].v.length>30||ws[a].f)continue
      const {r,c}=XLSX.utils.decode_cell(a)
      if(ws['!rows']?.[r]?.hidden||ws['!cols']?.[c]?.hidden)continue
      const h=header(ws[a].v)
      if(!h)continue
      if(!rows.has(r))rows.set(r,new Map())
      const cols=rows.get(r)
      cols.set(h,cols.has(h)?null:XLSX.utils.encode_col(c))
    }
    for(const [r,cols] of rows)for(const [type,key] of keys.entries()){
      if(!key.every(k=>cols.get(k)))continue
      const fields=[...cols].filter(([k,v])=>v&&canShare.test(k))
      if(fields.length)list.push({type,cols,fields,r:r+1,key})
    }
    return list.sort((a,b)=>a.r-b.r)
  }
  function scan(wb){
    const found=new Set()
    for(const [i,n] of wb.SheetNames.entries())if(!wb.Workbook?.Sheets?.[i]?.Hidden)
      for(const t of tables(wb.Sheets[n]))found.add(t.type)
    return [...found]
  }
  function entries(doc){
    const index=new Map()
    for(const [i,sheet] of doc.wb.SheetNames.entries()){
      const ws=doc.wb.Sheets[sheet]
      if(doc.wb.Workbook?.Sheets?.[i]?.Hidden||!ws?.['!ref']||ws['!protect'])continue
      const blocks=tables(ws),end=XLSX.utils.decode_range(ws['!ref']).e.r+1
      for(const [j,b] of blocks.entries()){
        const last=Math.min(blocks[j+1]?.r-1||end,b.r+20000)
        for(let r=b.r+1;r<=last;r++){
          if(ws['!rows']?.[r-1]?.hidden)continue
          const row=b.key.map(k=>ws[b.cols.get(k)+r])
          if(row.some(c=>!c||c.f||c.F||c.t==='e'||c.v==null))continue
          const parts=row.map(c=>String(c.v).normalize('NFC').trim())
          if(parts.some(v=>!v||/^(?:총계|소계|합계|계|-)$/.test(v)))continue
          const id=JSON.stringify([b.type,...parts])
          index.set(id,index.has(id)?null:{sheet,r,b,ws})
        }
      }
    }
    return index
  }
  function plan({source,target,changes}){
    const edits=[],issues=[]
    if(!!source.wb.Workbook?.WBProps?.date1904!==!!target.wb.Workbook?.WBProps?.date1904)return {edits,issues}
    const dest=entries(target)
    for(const [id,x] of entries(source)){
      if(!x||!dest.has(id))continue
      const y=dest.get(id)
      if(changes.some(v=>v.sheet===x.sheet&&x.b.key.some(k=>x.b.cols.get(k)+x.r===v.addr)))continue
      for(const [field,col] of x.b.fields){
        const edit=changes.find(v=>v.sheet===x.sheet&&v.addr===col+x.r)
        if(!edit)continue
        if(!y){issues.push('같은 식별 정보가 여러 행에 있습니다.');continue}
        const destCol=y.b.cols.get(field)
        if(!destCol)continue
        const addr=destCol+y.r,cell=y.ws[addr]
        if(!cell&&target.legacy||cell?.f||cell?.F)continue
        edits.push({sheet:y.sheet,addr,raw:edit.raw,expected:edit.before,reason:field})
      }
    }
    return {edits,issues}
  }
  self.RelTables={scan,plan}
})()
