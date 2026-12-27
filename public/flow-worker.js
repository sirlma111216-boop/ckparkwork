'use strict'
// A short-lived local worker for one saved ledger version. Reuse the parsed
// detail rows for both destinations. No workbook travels over the network.
self.FormDrivers=Object.create(null)
importScripts('vendor/xlsx.full.min.js','excel-match.js','forms-package.js','forms-daily.js',
  'sheet-calc.js','sheet-items.js','flow-source.js','flow-report.js','flow-monthly.js')
let source
let editedRows
async function readBook(file){
  const bytes=new Uint8Array(await file.arrayBuffer())
  if(bytes[0]===0x50)OfficePackage.open(bytes)
  else if(bytes[0]!==0xd0||bytes[1]!==0xcf)throw Error('format')
  return XLSX.read(bytes,{type:'array',cellFormula:true,cellDates:false,cellNF:true,cellText:true,
    cellStyles:true,cellHTML:false,bookVBA:false})
}
// Historical sheets can contain transactions the office combined, split or
// excluded by hand. A normal save must not backfill unrelated historical rows.
function projection(kind,previous){
  const report=kind==='report'
  const result=report?{...source,income:{...source.reportIncome},holdTypes:source.reportHoldTypes,
    receipts:source.receipts.filter(r=>r.reportDay===source.day)}:{...source,income:{...source.income}}
  if(!editedRows)return result
  const owned=Object.keys(previous?.records||{})
  const touched=row=>editedRows.has(row.id.slice(1))
  const types=new Set(owned.filter(k=>k.startsWith(source.day+':income:')).map(k=>k.split(':')[2].split('-')[0]))
  for(const r of source.receipts)if(touched(r)){
    const cashCare=report&&r.type==='care'&&/현금/.test(r.category)
    types.add(cashCare?'cash':r.type)
  }
  // Keep all same-category receipts when computing the day's new total.
  for(const k of Object.keys(result.income))if(!types.has(k))delete result.income[k]
  result.expenses=source.expenses.filter(r=>touched(r)||owned.includes(source.day+':expense:'+r.id))
  return result
}
self.onmessage=async({data:job})=>{
  try{
    const {file,day,kind,previous}=job
    if(kind==='repair'||kind==='verify'){
      importScripts('flow-audit.js','flow-statement.js','flow-repair.js')
      const wb=await readBook(file)
      const result=kind==='repair'?FlowRepair.plan(await readBook(job.ledger),wb,job.ym,job.until):FlowRepair.verify(wb,job.plan)
      postMessage({result})
      return
    }
    const wb=await readBook(file)
    if(kind==='ledger'){
      editedRows=job.full?null:new Set(job.edited.map(a=>a.replace(/^[A-Z]+/,'')))
      source=FlowSource.read({wb,day,sheet:job.sheet,edited:job.edited})
      const careNeeded=source.valid&&!source.holdTypes.some(k=>k==='bank'||k==='care')&&
        (source.reportIncome.care!=null||!!job.care)
      if(careNeeded&&['medical','combined'].includes(job.care)){
        source.careRule=job.care
        if(source.mixedCare)source.issues=source.issues.filter(s=>!s.startsWith('계좌 정산과 간병비가 함께'))
      }
      const {valid,issues,notes}=source
      postMessage({result:{valid,issues,notes,careNeeded}})
      return
    }
    if(!source?.valid||source.day!==day)throw Error('source')
    const planner=kind==='report'?FlowReport:FlowMonthly
    const projected=projection(kind,previous)
    if(kind==='report')projected.splitCare=source.mixedCare&&!source.holdTypes.includes('bank')&&!source.holdTypes.includes('care')
    if(kind==='report'&&source.careRule)projected.reportAmounts=source.reportIncome
    const plan=planner.plan({wb,day,previous,sourceDay:day,source:projected})
    if(plan.valid&&plan.edits.length){
      SheetItems.prepare(wb,plan,plan.edits,plan.rowGroups)
      if(kind==='monthly')plan.formulaCaches=SheetItems.totals(wb,plan,plan.edits)
    }
    delete plan.rowGroups
    postMessage({result:plan})
  }catch{
    postMessage({error:'연결 장부를 읽지 못했습니다. 암호, 시트와 양식을 확인하세요.'})
  }
}
