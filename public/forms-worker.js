'use strict'
self.FormDrivers=Object.create(null)
let primary
importScripts('vendor/xlsx.full.min.js','excel-match.js','forms-package.js','forms-daily.js','fee-audit.js','forms-fees.js','forms-settle.js')
importScripts('sheet-calc.js','sheet-style.js','sheet-model.js','sheet-blocks.js','sheet-items.js')
importScripts('manual-reader.js','blocks-fees.js','blocks-books.js','blocks-people.js','blocks-patterns.js','sheet-pictures.js')
importScripts('blocks-register.js','blocks-vouchers.js','blocks-withholding.js','rel-cash.js')

// Reference workbooks remain in this worker. Project the active sheet locally.
const cache=new WeakMap(),extract=ExcelMatch.extract
ExcelMatch.extract=(wb,kind)=>{
  if(!cache.has(wb))cache.set(wb,new Map())
  const kinds=cache.get(wb)
  if(!kinds.has(kind))kinds.set(kind,extract(wb,kind))
  return kinds.get(kind)
}
let current
// For additional workbooks without a domain-specific template, expose a bounded
// range of ordinary cells. Any other address is reachable via direct entry.
FormDrivers.workbook=({wb,sheet,cell})=>{
  const active=wb.Workbook?.Views?.[0]?.activeTab
  if(!sheet){
    const visible=wb.SheetNames.filter((_,i)=>!wb.Workbook?.Sheets?.[i]?.Hidden)
    sheet=visible.includes(wb.SheetNames[active])?wb.SheetNames[active]:visible[0]||wb.SheetNames[0]
    // A protected front page can contain just shapes. Do not override an
    // explicit choice, a matched date tab or a sheet with visible contents.
    if(wb.Sheets[sheet]?.['!protect']&&!FormPatterns.reference(wb.Sheets[sheet]).length)
      sheet=visible.find(n=>FormPatterns.reference(wb.Sheets[n]).length)||sheet
  }
  const ws=wb.Sheets[sheet],rows=[]
  const range=XLSX.utils.decode_range(ws['!ref']||'A1')
  const notes=['표에 없는 칸은 직접 입력에서 셀 주소를 추가하세요. 수식은 Excel에서 열 때 다시 계산됩니다.']
  for(let r=range.s.r;r<=Math.min(range.e.r,range.s.r+2499)&&rows.length<2500;r++){
    for(let c=range.s.c;c<=Math.min(range.e.c,range.s.c+127)&&rows.length<2500;c++){
      const a=XLSX.utils.encode_cell({r,c}),v=ws[a]
      if(!v||v.t==='z'||!['s','n','str'].includes(v.t))continue
      const type=v.t==='n'?XLSX.SSF.is_date(v.z||'')?'date':'number':'text'
      rows.push([a,cell(sheet,a,type)])
    }
  }
  return {sheet,notes,sections:[{title:'셀 목록',columns:['셀 위치','입력값'],description:'시트 앞부분의 값이 있는 셀을 최대 2,500칸까지 표시합니다. 다른 칸은 직접 입력으로 추가하세요.',rows}]}
}
const cellId=(sheet,addr)=>JSON.stringify([sheet,addr])
const ms=86400000
function dayOf(serial,old){
  if(typeof serial!=='number')return serial
  const date=new Date(Math.floor(serial)*ms+Date.UTC(1899,11,30)+(old?1462*ms:0))
  return Number.isFinite(date.getTime())?date.toISOString().slice(0,10):''
}
function validAddr(addr){
  return /^[A-Z]{1,3}[1-9]\d{0,6}$/.test(addr)&&XLSX.utils.decode_cell(addr).c<16384&&XLSX.utils.decode_cell(addr).r<1048576
}
function guarded(ws,addr,copyNumber=false){
  if(!ws||!validAddr(addr))return true
  const c=ws[addr],p=XLSX.utils.decode_cell(addr)
  if((c?.f&&!(copyNumber&&/^[\d()+\-*/., ]+$/.test(c.f)))||c?.F||ws['!protect'])return true
  return (ws['!merges']||[]).some(({s,e})=>s.r<=p.r&&p.r<=e.r&&s.c<=p.c&&p.c<=e.c&&(p.r!==s.r||p.c!==s.c))
}
function render(job){
  const {wb,code}=current,changed=new Map(),checkCopy=[]
  for(const item of job.edits){
    const {sheet,addr,raw}=item
    const ws=wb.Sheets[sheet]
    if(guarded(ws,addr)){
      // A literal sum typed as a past transaction may be an input in a new
      // day only. The driver independently confirms the copy and exact cell.
      if(!['report','ledger'].includes(code)||guarded(ws,addr,true)||!(raw===''||Number.isFinite(raw)))throw Error('edit')
      checkCopy.push(item)
    }
    if(!(typeof raw==='string'||Number.isFinite(raw)))throw Error('edit')
    changed.set(cellId(sheet,addr),raw)
  }
  const old=!!wb.Workbook?.WBProps?.date1904
  const value=(sheet,addr)=>{
    const id=cellId(sheet,addr)
    return changed.has(id)?changed.get(id):wb.Sheets[sheet]?.[addr]?.v
  }
  function cell(sheet,addr,type='text',suggest,reason,copyNumber=false){
    const ws=wb.Sheets[sheet],c=ws?.[addr]
    const display=v=>type==='date'?dayOf(v??'',old):v??''
    return {sheet,addr,type,locked:guarded(ws,addr,copyNumber),original:display(c?.v),value:display(value(sheet,addr)),
      suggest:suggest==null?undefined:display(suggest),reason:reason||'',formula:!copyNumber&&!!(c?.f||c?.F)}
  }
  const period=!job.sheet&&(code==='workbook'||current.kind==='careWork')?SheetItems.periodSheet(wb,current.day):''
  const ctx={...current,sheet:job.sheet||current.pictures?.[0]?.sheet||period,edits:job.edits,cell,value}
  let model
  try{model=FormDrivers[code](ctx)}catch(e){
    // A valid workbook may not be a supported automation template.
    if(checkCopy.length||job.edits.length&&!current.fallback)throw e
    current.fallback=true
  }
  if(!model||!wb.Sheets[model.sheet]||job.sheet&&model.sheet!==job.sheet){
    if(checkCopy.length)throw Error('edit')
    model=FormDrivers.workbook(ctx)
    model.issues=['이 시트는 원본 양식으로 열었습니다. 자동 작성 규칙이 적용되지 않습니다.']
    model.generic=true
  }
  if(!model||!wb.Sheets[model.sheet])throw Error('layout')
  if(checkCopy.some(e=>!model.copyTo||e.sheet!==model.sheet||!model.clearOnCopy?.includes(e.addr)))throw Error('edit')
  model.sections ||= []
  model.issues ||= []
  if(current.siteConflict)model.issues.unshift('사업장이 다르게 인식된 자료가 있습니다. 연결한 원본과 대상 사업장을 확인하세요.')
  model.notes ||= []
  // Additional input cells in a user's own variant of the same printed form.
  if(job.manual.length){
    const rows=[]
    for(const {sheet,addr,type:given} of job.manual){
      const ws=wb.Sheets[sheet]
      if(!ws||!validAddr(addr))continue
      const c=ws[addr],type=given||(c?.t==='n'?(XLSX.SSF.is_date(c.z||'')?'date':'number'):'text')
      rows.push([sheet,addr,cell(sheet,addr,type)])
    }
    if(rows.length)model.sections.push({title:'직접 추가한 입력 칸',columns:['시트','위치','입력값'],rows})
  }
  if(model.copyTo&&wb.SheetNames.some(x=>x.toLowerCase()===model.copyTo.toLowerCase()))throw Error('existing')
  return {...model,old,sheets:wb.SheetNames}
}
async function read(file,kind,main=false){
  const bytes=new Uint8Array(await file.arrayBuffer())
  if(bytes[0]===0x50)OfficePackage.open(bytes)
  else if(bytes[0]!==0xd0||bytes[1]!==0xcf)throw Error('format')
  const large=!main&&kind==='bank'
  const wb=XLSX.read(bytes,{type:'array',cellFormula:true,cellDates:false,cellNF:!large,cellText:!large,cellStyles:main,cellHTML:false,bookVBA:false})
  if(!wb.SheetNames.length)throw Error('empty')
  if(main){
    primary={legacy:bytes[0]===0xd0}
    if(!wb.SheetNames.some(n=>Object.keys(wb.Sheets[n]).some(a=>{
      if(a[0]==='!')return false
      const c=wb.Sheets[n][a]
      return c?.f||c?.F||c?.v!=null&&c.v!==''
    })))primary.pictures=await SheetPictures.read(bytes,wb)
    try{primary.styles=await SheetStyle.open(bytes,wb)}catch{}
  }
  return wb
}
self.onmessage=async({data:job})=>{
  if(job.token){
    try{
      const value=job.block?current.tile(job.block):current.find(job.query,job.last)
      postMessage({token:job.token,value})
    }catch{postMessage({token:job.token,error:true})}
    return
  }
  let unmodified
  try{
    if(job.file){
      const {code,day,g,kind}=job
      if(['payroll','transfer','tax','pension'].includes(code))importScripts('forms-pay.js')
      if(['tax','pension'].includes(code))importScripts('forms-tax.js')
      const wb=await read(job.file,kind,true)
      const sources={}
      for(const {kind,file} of job.refs){
        const src=await read(file,kind)
        ;(sources[kind]||=[]).push(src)
      }
      current={...primary,code,wb,kind,day,ym:day.slice(0,7),g,sources,siteConflict:job.siteConflict}
    }
    // A confirmed rollover uses a clean local baseline for every generation.
    // The immutable workbook stays available for reset and revalidation.
    const stale=current.code==='ledger'&&FormDrivers.ledger.monthSource(current)
    const rollover=stale&&(!job.sheet||job.sheet===stale.sheet)?stale:null
    const clean=rollover&&job.cleanMonth===true
    const restored=[]
    if(clean){
      const {summary,sheet,patches}=rollover
      unmodified=current.wb
      const ws={...unmodified.Sheets[sheet]}
      const explicit=new Set(job.edits.filter(e=>e.sheet===sheet).map(e=>e.addr))
      for(const addr of summary.clear){
        const cell=ws[addr]={...ws[addr],t:'z'}
        for(const k of ['f','v','w','r','h'])delete cell[k]
        if(!explicit.has(addr))restored.push({sheet,addr,raw:'',source:'이전 자료 비움'})
      }
      for(const e of patches){
        const {addr,raw}=e
        ws[addr]={...ws[addr],v:raw,t:typeof raw==='number'?'n':raw?'s':'z',w:undefined}
        if(!explicit.has(addr))restored.push(e)
      }
      current.wb={...unmodified,Sheets:{...unmodified.Sheets,[sheet]:ws}}
    }
    const derivedEdits=current.siteConflict?[]:RelCash.subtotals({wb:current.wb,k:current.kind},job.edits)
    if(derivedEdits.length)job.edits=job.edits.concat(derivedEdits)
    let model=render(job)
    if(current.code==='ledger'&&job.edits.length&&(!rollover||clean)){
      const accounts=FormDrivers.ledger.accounts(current,model,job.edits)
      if(accounts.edits.length){
        job.edits=job.edits.concat(accounts.edits)
        derivedEdits.push(...accounts.edits)
        model=render(job)
      }
      model.issues.push(...accounts.issues)
    }
    if(derivedEdits.length){
      model.derivedEdits=derivedEdits
      model.notes.push(current.code==='ledger'
        ?'명세에 직접 표시된 계정별로 상단 자금 현황 '+derivedEdits.length+'칸을 합산했습니다.'
        :'수정한 수납 내역의 기존 합계가 일치하여 합계 '+derivedEdits.length+'칸도 함께 계산했습니다.')
    }
    if(rollover&&model.sheet===rollover.sheet&&!model.copyTo&&model.sections.length){
      if(clean){
        model.resetMonth=rollover.summary.clear
        const active=new Set(derivedEdits.map(e=>e.addr))
        model.derivedEdits=restored.filter(e=>!active.has(e.addr)).concat(derivedEdits)
        model.notes.unshift('직전 월과 일치한 과거 거래를 정리하고 당월 거래와 전월 잔액을 반영했습니다.')
      }else{
        model.staleMonth=rollover.summary
        model.issues.unshift('직전 월 시트와 일치하는 과거 거래가 남아 있습니다. 정리 전에 이월액과 거래일을 확인하세요.')
      }
    }
    model.paper=await SheetModel.project(current,model,job)
    if(current.pictures?.length){
      const pictures=current.pictures.filter(p=>p.sheet===model.paper.sheet)
      if(pictures.length){
        model.paper.pictures=pictures.map(p=>p.blob)
        model.paper.readOnly=true
      }
    }
    model.historic=['ledger','report'].includes(current.code)&&!model.copyTo&&!model.sections.length
    if(model.paper.damaged){
      model.issues.unshift('시트 내부 데이터가 손상되어 읽기 전용으로 표시합니다. Excel에서 복구한 별도 사본을 사용하세요.')
      if(job.edits.length&&!job.preview)throw Error('damaged')
      if(!job.preview){
        model.copyTo=''
        model.paper.name=model.sheet
        for(const s of model.sections)for(const row of s.rows)for(const c of row)if(c?.addr)c.locked=true
      }
    }
    if(!model.paper.damaged&&!job.preview&&current.wb.Sheets[model.sheet]?.['!protect']&&model.paper.visible.includes(model.sheet)){
      const protectedGroups=FormPatterns.reference(current.wb.Sheets[model.sheet])
      model.paper.protected=true
      SheetItems.prepare(current.wb,model,[],protectedGroups,current.legacy)
    }else if(!model.paper.readOnly){
      let groups=[]
      try{groups=SheetBlocks.detect(current.wb,model,current.code,current.kind)}catch{
        model.notes.push('입력 범위를 자동으로 찾지 못했습니다. 원본 양식에서 범위를 지정하세요.')
      }
      const custom=SheetItems.custom(current.wb.Sheets[model.sheet],job.ranges?.[model.sheet],current.legacy)
      SheetItems.prepare(current.wb,model,job.edits,[...groups,...custom],current.legacy)
      if(!current.legacy&&!model.copyTo&&['monthly','bank','receipt','cash'].includes(current.kind))
        model.formulaCaches=SheetItems.totals(current.wb,model,job.edits)
    }
    // A save may run after switching from the input tab to an invoice or
    // read-only cover. The edit set still belongs to the entire workbook.
    if(!current.legacy&&!model.copyTo&&!model.paper.damaged&&['feeTotal','feeDetail'].includes(current.kind))
      model.formulaCaches=SheetItems.totals(current.wb,model,job.edits,current.kind)
    // Some files open on a cover or summary. Keep it visible and offer a
    // direct link to the first tab with actual inputs, without staging edits.
    if(!job.preview&&!model.copyTo&&!model.paper.damaged&&!model.paper.pictures&&!job.edits.length&&
      !model.paper.groups?.some(g=>!g.readOnly)&&model.paper.visible.length>1){
      if(current.entryTab===undefined){
        current.entryTab=''
        for(const sheet of model.paper.visible){
          if(sheet===model.sheet||current.wb.Sheets[sheet]?.['!protect'])continue
          try{
            const candidates=SheetBlocks.detect(current.wb,{sheet,sections:[]},'workbook',current.kind)
            if(candidates.some(g=>!g.readOnly&&g.rows.length)){current.entryTab=sheet;break}
          }catch{}
        }
      }
      if(current.entryTab!==model.sheet)model.paper.entryTab=current.entryTab
    }
    postMessage({model})
  }catch(error){
    const message=error.message==='damaged'?'시트 내부 오류로 저장할 수 없습니다. 복구한 사본을 사용하세요.':
      error.message==='existing'?'이미 해당 날짜의 시트가 있습니다. 그 시트를 선택하세요.':
      error.message==='edit'?'수식이나 병합된 보조 칸은 직접 수정할 수 없습니다.':
      /password|encrypt/i.test(error.message)?'암호화된 자료입니다. 잠금이 없는 사본을 선택하세요.':
      error.message==='format'?'Excel에서 열리는 XLS·XLSX·XLSM 양식을 확인하세요.':
      '양식을 분석하지 못했습니다. 대상 파일의 종류와 시트를 확인한 뒤 참고 자료를 줄여 다시 시도하세요.'
    postMessage({error:message})
  }finally{if(unmodified)current.wb=unmodified}
}
