'use strict'
// Read-only local analysis. No path, cell contents or join keys in stdout.
const {isMainThread,Worker,workerData,parentPort}=require('node:worker_threads')
const path=require('node:path'),fs=require('node:fs'),crypto=require('node:crypto'),vm=require('node:vm')
const filesAt=root=>{
  const result=[],dirs=[root]
  for(const d of dirs)for(const item of fs.readdirSync(d,{withFileTypes:true})){
    const p=path.join(d,item.name)
    if(item.isDirectory())dirs.push(p)
    else if(item.isFile()&&!item.name.startsWith('~$')&&/\.xls[xmb]?$/i.test(item.name))result.push(path.relative(root,p))
  }
  return result
}
async function inspect({root,parts,salt}){
  const X=global.XLSX=require('../public/vendor/xlsx.full.min.js')
  global.self=global
  require('../public/excel-classify.js')
  global.OfficePackage=vm.runInThisContext(fs.readFileSync(require.resolve('../public/forms-package.js'),'utf8')+'\nOfficePackage')
  require('../public/rel-index.js')
  const tokens=(map,s)=>map.add(crypto.createHmac('sha256',salt).update(s).digest('base64').slice(0,20))
  for(const [id,name] of parts){
    let stage='read'
    try{
      const bytes=new Uint8Array(fs.readFileSync(path.join(root,name)))
      if(bytes[0]!==0xd0&&bytes[0]!==0x50){parentPort.postMessage({id,error:'format'});continue}
      stage='parse'
      const wb=X.read(bytes,{type:'array',cellText:false,cellStyles:true,cellHTML:false,cellNF:true,cellFormula:true})
      stage='audit'
      const {kind:k,g,ym}=ExcelClassify.classify(wb,name,'0000-00')
      const ext=await RelIndex.external(bytes)
      const meta={id,k,g,ym,links:ext,formulas:0,external:0,between:0,badRefs:0,sheets:wb.SheetNames.length,hidden:0}
      const hits=new Set()
      for(const [no,tab] of wb.SheetNames.entries()){
        const ws=wb.Sheets[tab],rows=new Map(),hide=wb.Workbook?.Sheets?.[no]?.Hidden
        if(hide)meta.hidden++
        for(const a in ws){
          if(a[0]==='!')continue
          const v=ws[a]
          if(v?.f){
            meta.formulas++
            if(/#REF!/.test(v.f))meta.badRefs++
            if(/\[[^\]]+\][^!]*!/.test(v.f))meta.external++
            else if(v.f.includes('!'))meta.between++
          }
          if(hide||v?.v==null||v.t==='z'||v.t==='e')continue
          const {r,c}=X.utils.decode_cell(a)
          if(ws['!rows']?.[r]?.hidden||ws['!cols']?.[c]?.hidden)continue
          if(!rows.has(r))rows.set(r,[])
          rows.get(r).push(v)
        }
        for(const row of rows.values()){
          if(row.length<2||row.length>100)continue
          const amounts=[],days=[],items=[]
          for(const cell of row){
            const v=cell.v
            if(typeof v==='number'){
              if(v>25000&&v<85000&&X.SSF.is_date(cell.z||''))days.push(Math.floor(v)+(wb.Workbook?.WBProps?.date1904?1462:0))
              else if(Number.isSafeInteger(v)&&Math.abs(v)>=1000&&Math.abs(v)<1e10&&v%1000000!==0)amounts.push(v)
            }else if(typeof v==='string'&&v.length<=50){
              const t=v.normalize('NFKC').trim().replace(/\s/g,'')
              if(t.length>=2&&/[가-힣]/.test(t)&&!/(합계|총계|소계|현금|예금|공단|수입|지출|세액|소득|과장|이사장|카드|정산|납부|이월|보험|^국민\d|^하나\d|계좌|대체|급여|지급|^기업\d)/.test(t))items.push(t)
            }
          }
          if(!amounts.length||!items.length)continue
          for(const t of items.slice(0,2))for(const a of amounts.slice(0,4)){
            if(days.length)tokens(hits,JSON.stringify([g,'d',days[0],t,a]))
            if(ym>'0000-00')tokens(hits,JSON.stringify([g,'m',ym,t,a]))
          }
        }
      }
      parentPort.postMessage({...meta,hits:[...hits]})
    }catch(e){parentPort.postMessage({id,error:/password|encrypt/i.test(e.message)?'password':stage})}
  }
}
async function run(root,n=4){
  const files=filesAt(root),rows=[],index=new Map(),salt=crypto.randomBytes(32)
  let count=0
  console.log('workbooks',files.length)
  await Promise.all(Array.from({length:n},(_,i)=>new Promise((resolve,reject)=>{
    const parts=files.map((name,j)=>[j,name]).filter(([j])=>j%n===i)
    const w=new Worker(__filename,{workerData:{root,parts,salt}})
    w.on('message',e=>{
      for(const h of e.hits||[]){
        if(!index.has(h))index.set(h,[])
        const ids=index.get(h)
        if(ids.length<13)ids.push(e.id)
      }
      delete e.hits
      rows[e.id]={...e,path:files[e.id]}
      if(++count%500===0)console.log('inspected',count)
    })
    w.on('error',reject)
    w.on('exit',code=>code?reject(Error('worker failed')):resolve())
  })))
  const links=new Map()
  for(const ids of index.values()){
    if(ids.length<2||ids.length>12)continue
    for(let i=0;i<ids.length;i++)for(const b of ids.slice(i+1)){
      const a=ids[i]
      if(rows[a].k===rows[b].k)continue
      const k=Math.min(a,b)+':'+Math.max(a,b)
      links.set(k,(links.get(k)||0)+1)
    }
  }
  const stats={},pairs={}
  for(const row of rows){
    const type=row.error||'readable'
    stats[type]=(stats[type]||0)+1
    if(row.error)continue
    for(const k of ['sheets','formulas','external','between','badRefs','hidden'])stats[k]=(stats[k]||0)+row[k]
    if(row.links.length)stats.linkBooks=(stats.linkBooks||0)+1
    if(row.external)stats.extBooks=(stats.extBooks||0)+1
  }
  for(const [k,count] of links){
    if(count<2)continue
    const [a,b]=k.split(':').map(j=>rows[j].k)
    const key=[a,b].sort().join('-')
    pairs[key]=(pairs[key]||0)+1
  }
  console.log(stats,Object.entries(pairs).sort((a,b)=>b[1]-a[1]).slice(0,50))
  if(count!==files.length||stats.audit||stats.read)throw Error('incomplete')
  return {rows,links:[...links],stats}
}
if(!isMainThread)inspect(workerData)
else if(require.main===module&&process.argv[2])run(process.argv[2]).catch(()=>{console.error('audit failed');process.exitCode=1})
module.exports=run
