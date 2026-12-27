'use strict'
// Read-only, local compatibility audit. Emits counts, never document names or values.
// Run: node tests/sheet-census.cjs <directory> [parallelism] [--project] [--items]
const fs=require('node:fs'),path=require('node:path'),vm=require('node:vm')
const {Worker,isMainThread,parentPort,workerData}=require('node:worker_threads')
const lib=name=>fs.readFileSync(path.join(__dirname,'../public',name),'utf8')
const count=(obj,key,n=1)=>obj[key]=(obj[key]||0)+n
const max=(obj,key,n)=>obj[key]=Math.max(obj[key]||0,n)
function enumerate(root){
  const files=[],directories=[root]
  for(const dir of directories)for(const d of fs.readdirSync(dir,{withFileTypes:true})){
    const file=path.join(dir,d.name)
    if(d.isDirectory())directories.push(file)
    if(d.isFile()&&/\.xls[xmb]?$/i.test(d.name)&&!d.name.startsWith('~$'))files.push(file)
  }
  return files
}
function sheetStats(ws,hidden,X,s){
  count(s,'sheets')
  if(hidden)count(s,'hiddenSheets')
  if(!ws?.['!ref'])count(s,'noRange')
  if(!ws)return
  const {r,c}=X.utils.decode_range(ws['!ref']||'A1').e
  const area=(r+1)*(c+1),merges=ws['!merges']||[]
  max(s,'maxRows',r+1);max(s,'maxColumns',c+1);max(s,'maxArea',area);max(s,'maxMerges',merges.length)
  if(merges.length)count(s,'merged')
  if(ws['!protect'])count(s,'protected')
  if(ws['!autofilter'])count(s,'filters')
  if(ws['!rows']?.some(x=>x?.hidden))count(s,'hiddenRows')
  if(ws['!cols']?.some(x=>x?.hidden))count(s,'hiddenColumns')
  if(ws['!rows']?.some(x=>x?.hpt||x?.hpx))count(s,'heights')
  if(ws['!cols']?.some(x=>x?.width||x?.wpx))count(s,'widths')
  for(const n of [10000,30000,100000,500000])if(area>n)count(s,'areaOver'+n)
  for(const n of [200,1000,5000])if(r>=n)count(s,'rowsOver'+n)
  for(const n of [26,64,128])if(c>=n)count(s,'colsOver'+n)
  let cells=0,formula=0,number=0,fill=0,text=0,links=0,comments=0
  for(const a in ws){
    if(a[0]==='!')continue
    const v=ws[a]
    if(!v)continue
    if(v.f||v.F)formula++
    if(v.t==='n'&&v.z&&v.z!=='General')number++
    if(v.s?.patternType&&v.s.patternType!=='none')fill++
    if(v.t==='s')text++
    if(v.l)links++
    if(v.c)comments++
    cells++
  }
  for(const [key,n] of Object.entries({formula,number,fill,text,links,comments}))if(n)count(s,key)
  max(s,'maxCells',cells)
  count(s,'cells',cells)
}
async function projection(current,sheet,stats){
  const {wb,legacy}=current,old=!!wb.Workbook?.WBProps?.date1904
  try{
    const view=await SheetModel.project(current,{sheet,old},{edits:[]})
    if(view.sheet!==sheet||view.rowCount<1||view.colCount<1||
        view.merges.length!==(wb.Sheets[sheet]['!merges']||[]).length)throw Error('geometry')
    if(view.blocks){
      count(stats,'tiled')
      for(const block of view.blocks)current.tile(block)
    }
    if(view.limited){
      count(stats,'limited')
      count(stats,legacy?'limitedBiff':'limitedOoxml')
      if(wb.Sheets[sheet]['!ref'])count(stats,'limitedWithRange')
    }
    if(view.readOnly)count(stats,'readOnly')
    if(view.approvals.length){
      count(stats,'approvals',view.approvals.length)
      count(stats,'approvalSheets')
    }
    count(stats,'success')
    return true
  }catch{
    count(stats,'failed')
    return false
  }
}
async function inspect(files,root,project){
  global.self=global
  const X=global.XLSX=require('../public/vendor/xlsx.full.min.js')
  require('../public/excel-classify.js')
  const OfficePackage=vm.runInThisContext(lib('forms-package.js')+'\nOfficePackage')
  const stats={extensions:{},types:{},categories:{},sheets:{},formats:{}}
  let itemCheck,pictures,protectedOutline
  if(workerData.items){
    stats.items={}
    stats.byKind={}
    stats.recognition={}
    const context=vm.createContext({XLSX:X,TextDecoder,TextEncoder,Blob,DecompressionStream,Response,URL})
    context.self=context
    context.importScripts=(...scripts)=>{
      for(const f of scripts)if(!f.startsWith('vendor/'))vm.runInContext(lib(f),context)
    }
    vm.runInContext(lib('forms-worker.js'),context)
    context.importScripts('forms-pay.js','forms-tax.js')
    pictures=vm.runInContext('(bytes,wb)=>SheetPictures.read(bytes,wb)',context)
    protectedOutline=vm.runInContext('ws=>FormPatterns.reference(ws)',context)
    itemCheck=vm.runInContext(`(input)=>{
      current=input
      const model=render({sheet:input.sheet,edits:[],manual:[]})
      const groups=SheetBlocks.detect(input.wb,model,input.code,input.kind)
      model.paper={hiddenRows:[]}
      SheetItems.prepare(input.wb,model,[],groups,input.legacy)
      return model.paper.groups.map(g=>{
        const ws=input.wb.Sheets[model.sheet]
        if(g.inferred&&!g.readOnly&&g.role!=='checklist'){
          for(const {r,col} of g.items)if(ws[col+r]?.f||ws[col+r]?.F||ws['!rows']?.[r-1]?.hidden||ws['!cols']?.[XLSX.utils.decode_col(col)]?.hidden)
            throw Error('bad input')
        }
        return g.role==='checklist'?'checklist':g.readOnly?g.method||'reference':g.method||'table'
      })
    }`,context)
  }
  if(project){
    for(const name of ['sheet-style','sheet-calc','sheet-model'])require('../public/'+name+'.js')
    stats.projection={success:0,failed:0,limited:0,approvals:0,files:0}
  }
  for(const [i,file] of files.entries()){
    if(i%50===0)parentPort.postMessage({progress:i,projection:stats.projection})
    const ext=path.extname(file).slice(1).toLowerCase()
    count(stats.extensions,ext)
    let stage='read'
    try{
      if(ext==='xlsb'){count(stats.types,'xlsb');continue}
      if(fs.statSync(file).size>33554432){count(stats.types,'large');continue}
      const b=fs.readFileSync(file)
      const bytes=new Uint8Array(b.buffer,b.byteOffset,b.byteLength)
      const zip=b[0]===0x50&&b[1]===0x4b,biff=b[0]===0xd0&&b[1]===0xcf
      if(!zip&&!biff){
        const html=/<\s*(?:!doctype\s+html|html|table|head)\b/i.test(b.subarray(0,4096).toString())
        count(stats.types,html?'html':'format')
        continue
      }
      if(zip){
        stage='package'
        const {entries}=OfficePackage.open(bytes)
        if([...entries.keys()].some(k=>/^xl\/drawings\/drawing\d+\.xml$/.test(k)))count(stats.formats,'drawings')
        if(entries.has('xl/vbaProject.bin'))count(stats.formats,'vba')
      }
      stage='parse'
      const wb=X.read(bytes,{type:'array',cellFormula:true,cellDates:false,cellNF:true,cellText:true,cellStyles:true,cellHTML:false,bookVBA:false})
      if(!wb.SheetNames.length)throw Error('empty')
      stage='inspect'
      const {kind,ym,g}=ExcelClassify.classify(wb,path.relative(root,file),'2000-01')
      const current={wb,legacy:biff}
      if(project){
        try{current.styles=await SheetStyle.open(bytes,wb)}
        catch{count(stats.projection,'styleOpenErrors')}
      }
      let success=true
      const methods=new Set()
      for(const [index,name] of wb.SheetNames.entries()){
        sheetStats(wb.Sheets[name],wb.Workbook?.Sheets?.[index]?.Hidden,X,stats.sheets)
        if(itemCheck){
          const ws=wb.Sheets[name]
          const code=({ledger:'ledger',report:'report',careWork:'care',carePay:'care',card:'card',tax:'tax',transfer:'transfer',payroll:'payroll',feeDetail:'fees',feeTotal:'fees',pension:'pension'})[kind]||'workbook'
          if(wb.Workbook?.Sheets?.[index]?.Hidden||ws['!protect']){
            count(stats.items,'hiddenOrProtected')
            if(!wb.Workbook?.Sheets?.[index]?.Hidden&&protectedOutline(ws).length)methods.add('protected')
          }
          else try{
            const raw=ws[code==='report'?'E5':'D3']?.v
            const day=['report','ledger'].includes(code)&&Number.isFinite(raw)&&raw>30000&&raw<100000?
              new Date((Math.floor(raw)+(wb.Workbook?.WBProps?.date1904?1462:0)-25569)*86400000).toISOString().slice(0,10):ym+'-01'
            const n=itemCheck({...current,day,g,ym:day.slice(0,7),sheet:name,code,kind,sources:{}})
            count(stats.items,'checked')
            if(n.length){count(stats.items,'withBlocks');for(const key of n)methods.add(key)}
          }catch{count(stats.items,'failed')}
        }
        if(project&&!await projection(current,name,stats.projection))success=false
      }
      if(project&&success)count(stats.projection,'files')
      if(itemCheck){
        if(!methods.size){
          const pics=await pictures(bytes,wb)
          if(pics.length){methods.add('image');count(stats.items,'pictureCount',pics.length)}
        }
        const priority=['layout','table','checklist','series','reference','columns','index','image','protected']
        const method=priority.find(k=>methods.has(k))||'none'
        count(stats.recognition,method)
        if(priority.slice(0,4).includes(method)){count(stats.items,'filesWithBlocks');count(stats.byKind,kind)}
      }
      count(stats.categories,kind)
      count(stats.types,zip?'ooxml':'biff')
      max(stats.sheets,'maxTabs',wb.SheetNames.length)
    }catch(e){
      count(stats.types,/password|encrypt|protected/i.test(e.message)?'password':stage)
    }
  }
  return stats
}
async function main(root,n,project){
  const files=enumerate(root)
  const parallel=Math.min(Math.max(1,Math.trunc(+n)||3),6)
  const progress=Array(parallel).fill(0),totals={}
  const snapshots=[]
  let next=500
  console.log('Files',files.length)
  await Promise.all(progress.map((_,id)=>new Promise((resolve,reject)=>{
    const worker=new Worker(__filename,{workerData:{root,project,items:process.argv.includes('--items'),files:files.filter((_,i)=>i%parallel===id)}})
    worker.on('message',message=>{
      if('progress' in message){
        progress[id]=message.progress
        snapshots[id]=message.projection
        const sum=progress.reduce((a,b)=>a+b,0)
        if(sum>=next){
          const snapshot={}
          if(project)for(const stats of snapshots)for(const [k,v] of Object.entries(stats||{}))count(snapshot,k,v)
          console.log('Processed',sum,project?snapshot:'')
          next+=500
        }
        return
      }
      for(const [section,obj] of Object.entries(message)){
        const dest=totals[section]||={}
        for(const [k,n] of Object.entries(obj))(k.startsWith('max')?max:count)(dest,k,n)
      }
    })
    worker.on('error',reject)
    worker.on('exit',status=>status?reject(Error('worker')):resolve())
  })))
  console.log(JSON.stringify(totals,null,2))
  if(Object.values(totals.types).reduce((a,b)=>a+b,0)!==files.length)throw Error('incomplete')
  if(totals.items?.failed||totals.types.inspect)throw Error('items')
  if(project&&(totals.projection.failed||totals.projection.success!==(totals.sheets.sheets||0)))throw Error('projection')
}
const args=process.argv.slice(2).filter(k=>!['--project','--items'].includes(k))
if(!isMainThread)inspect(workerData.files,workerData.root,workerData.project).then(stats=>parentPort.postMessage(stats))
else if(require.main===module&&args.length)main(path.resolve(args[0]),args[1],process.argv.includes('--project')).catch(()=>{
  console.error('Incomplete audit. Check directory access and available memory.')
  process.exitCode=1
})
