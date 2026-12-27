'use strict'
self.FormDrivers=Object.create(null)
importScripts('vendor/xlsx.full.min.js','excel-match.js','forms-package.js','forms-daily.js','forms-fees.js','forms-settle.js','forms-pay.js','forms-tax.js',
  'sheet-calc.js','sheet-blocks.js','sheet-items.js','flow-source.js','flow-monthly.js','flow-report.js',
  'rel-index.js','rel-tables.js','rel-formulas.js','rel-core.js','rel-fees.js','rel-pay.js','rel-cash.js')
const modules=[RelFees,RelPay,RelCash]
let context
async function parse(file){
  const bytes=new Uint8Array(await file.arrayBuffer())
  if(bytes[0]===0x50)OfficePackage.open(bytes)
  else if(bytes[0]!==0xd0||bytes[1]!==0xcf)throw Error('format')
  return XLSX.read(bytes,{type:'array',cellFormula:true,cellDates:false,cellNF:true,cellText:true,cellStyles:true,cellHTML:false,bookVBA:false})
}
async function start(job){
  const {day,fields,source,standardFlow,docs}=job
  source.wb=await parse(job.file)
  const changes=job.changes||RelCore.merge(job.held||[],RelCore.delta(source,await parse(job.previous),fields))
  source.fileYm=source.ym
  context={day,ym:source.ym,source,changes,standardFlow}
  return {changes,links:RelCore.select(context,docs,modules)}
}
async function targetPlan({target,file,link,history}){
  target.wb=await parse(file)
  const plan=RelCore.plan(context,target,link,modules)
  const safe=RelCore.protect(target,plan,context.source.id,history)
  const {edits,issues,notes,records,matched,scope}=safe
  const sheet=edits[0]?.sheet
  const formulaCaches=target.legacy||!edits.length?[]:SheetItems.totals(target.wb,{sheet},edits,target.k)
  let formulas=0
  if(link.external&&!safe.conflict){
    const calc=RelFormulas.project(context,target,edits)
    for(const cache of calc.caches)formulas+=Object.keys(cache.values).length
    formulaCaches.push(...calc.caches.map(c=>({...c,external:true})))
    issues.push(...calc.issues)
  }
  const children=edits.map(e=>({...e,before:target.wb.Sheets[e.sheet][e.addr]?.v??''}))
  const checks=plan.edits.map(({sheet,addr,raw})=>({sheet,addr,raw}))
  for(const c of formulaCaches)if(c.external)for(const [addr,raw] of Object.entries(c.values))checks.push({sheet:c.sheet,addr,raw,formula:target.wb.Sheets[c.sheet][addr].f})
  return {sheet,edits,children,records,matched,issues,notes,formulaCaches,formulas,scope,checks,
    explicit:!!formulas&&!plan.edits.length,hit:!!(plan.edits.length||matched||formulas)}
}
self.onmessage=async({data})=>{
  try{postMessage({result:await (data.source?start(data):targetPlan(data))})}
  catch{postMessage({error:'문서 양식 또는 연결 정보를 확인하세요. 자동 반영을 보류했습니다.'})}
}
