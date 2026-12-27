'use strict'
importScripts('vendor/xlsx.full.min.js','excel-classify.js','excel-match.js')
importScripts('forms-package.js','rel-index.js','rel-tables.js','day-bank.js','day-sales.js','day-ledgers.js','day-approval.js','day-payroll.js','day-facts.js')

// File bytes and extracted rows stay in this dedicated worker. Return only fixed
// classifications, dates, counts, sheet locations and row/column coordinates.
async function read(file,preview,styles=false) {
  const bytes=new Uint8Array(await file.arrayBuffer())
  if(!((bytes[0]===0x50&&bytes[1]===0x4b)||(bytes[0]===0xd0&&bytes[1]===0xcf))){
    const head=new TextDecoder().decode(bytes.subarray(0,4096))
    if(/<\s*(?:!doctype\s+html|html|table|head)\b/i.test(head))throw Error('html')
    throw Error('format')
  }
  const wb=XLSX.read(bytes,{type:'array',cellDates:false,cellHTML:false,cellText:false,cellStyles:styles,
    sheetRows:preview?100:0,cellFormula:true,bookVBA:false,bookFiles:false})
  if(!wb.SheetNames.length)throw Error('empty')
  return {wb,bytes}
}
// Inspect all visible template headers, not the first (often copied) sheet.
// The full amounts and subtotal checks run separately in the period action.
function flowMonths(wb,kind,g){
  const clean=v=>String(v??'').normalize('NFKC').replace(/\s+/g,'')
  const pad=n=>String(n).padStart(2,'0')
  const period=v=>{
    const m=clean(v).match(/(?:^|\D)((?:19|20|21)\d\d)[년./-](1[012]|0?[1-9])(?!\d)/)
    return m?m[1]+'-'+pad(m[2]):''
  }
  function dateOf(v){
    if(typeof v==='number'||/^\d{5,6}$/.test(v)){
      if(!(+v>=1&&+v<100000))return ''
      const days=Math.floor(+v)+(wb.Workbook?.WBProps?.date1904?1462:0)
      return new Date((days-25569)*86400000).toISOString().slice(0,10)
    }
    const m=clean(v).match(/^((?:19|20|21)\d\d)[년./-](\d\d?)[월./-](\d\d?)(?:일|\.)?(?:\([월화수목금토일]\))?$/)
    if(!m)return ''
    const d=m[1]+'-'+pad(m[2])+'-'+pad(m[3])
    return Number.isFinite(Date.parse(d))&&new Date(d).toISOString().slice(0,10)===d?d:''
  }
  const stamps=new Set()
  for(const [i,title] of wb.SheetNames.entries()){
    const s=wb.Sheets[title],name=clean(title)
    if(!s||wb.Workbook?.Sheets?.[i]?.Hidden||/테스트|예시|샘플|견본|연습|test|sample/i.test(name))continue
    const at=a=>clean(s[a]?.v)
    if(kind==='monthly'){
      if(at('A5')!=='입금일')continue
      const dates=new Set([name,at('A1'),at('A2')].map(period).filter(Boolean))
      if(dates.size===1)stamps.add([...dates][0])
    }else if(kind==='ledger'&&(g===1||g===3)){
      if(!/^((?:19|20|21)\d\d)[년./-](1[012]|0?[1-9])월?$/.test(name)||
         !at('G6').includes('잔액')||at('K6')!=='수입'||at('O6')!=='지출')continue
      const ym=period(name),caption=period(at('A2'))
      if(!caption||caption===ym)stamps.add(ym)
    }else if(g===2){
      const report=kind==='report'
      if(report?!/일일.*보고|총무과일보/.test(at('B2')):at('E4')!=='수입'||at('F4')!=='지출')continue
      const d=dateOf(s[report?'E5':'D3']?.v)
      if(!d)continue
      const n=name.match(/^(?:(\d{4})[년.-])?(\d\d?)[월.-](\d\d?)일?$/)
      if(n&&((n[1]&&n[1]!==d.slice(0,4))||pad(n[2])+'-'+pad(n[3])!==d.slice(5)))continue
      stamps.add(d)
    }
  }
  // Ignore an isolated sheet from another year. Keep an actual December /
  // January transition even if only one day of the new year has been entered.
  const years=new Map(),months=new Set()
  for(const d of stamps){
    const year=+d.slice(0,4)
    years.set(year,(years.get(year)||0)+1)
    months.add(d.slice(0,7))
  }
  return [...months].filter(ym=>{
    const y=+ym.slice(0,4)
    return years.size===1||years.get(y)>1||
      ym.endsWith('-01')&&months.has((y-1)+'-12')||ym.endsWith('-12')&&months.has((y+1)+'-01')
  }).sort()
}
async function scan({file,ym,path}){
  const {wb,bytes}=await read(file,true)
  const digest=await crypto.subtle.digest('SHA-256',bytes)
  const hash=Array.from(new Uint8Array(digest),x=>x.toString(16).padStart(2,'0')).join('')
  const meta=ExcelClassify.classify(wb,path,ym)
  // Keep link names and table signatures in the private device index only.
  if(typeof RelIndex!=='undefined'){
    try{meta.relations={links:await RelIndex.external(bytes),keys:RelTables.scan(wb)}}catch{
      meta.relations={links:[],keys:[],limited:true}
    }
  }
  if(meta.relations){
    meta.relations.audit=DayFacts.index(wb,meta)
    meta.relations.payroll=DayPayroll.scan(wb)
  }
  if(['monthly','ledger','report'].includes(meta.kind))meta.flowMonths=flowMonths(wb,meta.kind,meta.g)
  return {...meta,hash,sheets:wb.SheetNames.length}
}
async function match({files,ym}){
  const raw={}
  for(const [kind,file] of Object.entries(files)){
    const {wb}=await read(file,false)
    raw[kind]=ExcelMatch.extract(wb,kind)
  }
  const end=new Date(Date.UTC(+ym.slice(0,4),+ym.slice(5),0)).toISOString().slice(0,10)
  const result=[]
  for(const ch of ['hana','kb','general','cash']){
    const kind=ch==='cash'?'cash':'bank'
    if(!raw[kind])continue
    const a=raw[kind][ch], b=raw.receipt[ch]
    if(!a&&!b)continue
    const focus=ExcelMatch.compare(a,b,{lo:ym+'-01',hi:end})
    const all=ExcelMatch.compare(a,b)
    result.push({ch,from:a?.[0]?.sheet||'',to:b?.[0]?.sheet||'',focus,all})
  }
  // Do not report a perfect match if one of the chosen workbooks was unreadable.
  for(const kind of ['bank','cash']){
    if(raw[kind]&&!result.some(r=>(r.ch==='cash'?'cash':'bank')===kind))
      result.push({ch:kind==='cash'?'cash':'general',focus:{reason:'입금 열을 찾지 못했습니다.'},all:{reason:'입금 열을 찾지 못했습니다.'}})
  }
  return result
}
// A single reader processes many statements for the same ledger during one
// close. Reuse its parsed workbook only while its byte digest still matches.
const dayBooks=new Map()
self.onmessage=async e=>{
  try {
    if(e.data.action==='fee-repair'){
      const {file,peer,ym,after}=e.data
      self.FormDrivers=Object.create(null)
      importScripts('fee-audit.js','forms-fees.js')
      const wb=(await read(file,false,true)).wb,detail=(await read(peer,false,true)).wb
      const result=FormDrivers.fees({wb,kind:'feeTotal',ym,sources:{feeDetail:[detail]},
        value:(n,a)=>wb.Sheets[n]?.[a]?.v,cell:()=>({})})
      const plan=result.repairPlan
      if(after){
        const ok=!!plan&&FeeAudit.verify(wb,(await read(after[0],false,true)).wb,plan.total)&&
          FeeAudit.verify(detail,(await read(after[1],false,true)).wb,plan.detail)
        return self.postMessage({data:{ok}})
      }
      return self.postMessage({data:plan||null})
    }
    if(e.data.action==='day'){
      const job=e.data
      const {wb}=await read(job.file,false,job.k==='feeTotal')
      let ledger
      if(job.ledger){
        const cached=dayBooks.get(job.g)
        if(job.ledgerHash&&cached?.hash===job.ledgerHash)ledger=cached.wb
        else{
          ledger=(await read(job.ledger,false)).wb
          if(job.ledgerHash)dayBooks.set(job.g,{hash:job.ledgerHash,wb:ledger})
        }
      }
      const peer=job.peer?(await read(job.peer,false,true)).wb:null
      if(job.k==='feeTotal'&&peer){
        self.FormDrivers||=Object.create(null)
        importScripts('fee-audit.js','forms-fees.js')
      }
      if(job.g===2&&['cash','receipt','bank'].includes(job.k))importScripts('flow-office.js')
      const data=DayFacts.verify(job,wb,ledger,peer)
      if(job.payMonth){
        self.FormDrivers||=Object.create(null)
        importScripts('forms-pay.js')
        const refs=[]
        for(const file of job.taxFiles)refs.push((await read(file,false)).wb)
        DayPayroll.check(data,wb,refs,job.payMonth,job.day)
      }
      return self.postMessage({data})
    }
    if(e.data.action==='period'){
      importScripts('flow-audit.js','flow-sites.js','flow-statement.js','flow-source.js','flow-office.js')
      const {wb}=await read(e.data.file,false)
      const {kind,g}=e.data
      if(g===2&&['cash','receipt','bank'].includes(kind))return self.postMessage({data:FlowOffice.evidence(wb,kind)})
      const records=FlowAudit.inspect(wb,kind,g,e.data.checkDay)
      if(g===2&&kind==='ledger'&&records.length&&e.data.prior&&records[0].issues.includes('계좌별 기초 잔액 합계 불일치')){
        // Keep individual account identities inside the worker. Only compare
        // two adjacent books from the same linked folder and the same site.
        const first=records[0],date=new Date(first.date)
        date.setUTCDate(0)
        const prev=FlowAudit.inspect((await read(e.data.prior,false)).wb,'ledger',2).at(-1)
        if(prev?.date.startsWith(date.toISOString().slice(0,7)))FlowStatement.carry(prev,first)
      }
      if(g===2&&['ledger','report'].includes(kind))FlowOffice.attach(wb,kind,records)
      if(e.data.checkDay){
        const day=e.data.checkDay
        const rec=records.find(t=>t.date===(kind==='monthly'||g!==2?day.slice(0,7):day))
        if(rec)rec.dayStamp=await FlowAudit.dayStamp(wb,kind,day,g)
      }
      return self.postMessage({data:records})
    }
    if(e.data.action==='closing'){
      importScripts('forms-closing.js')
      const {wb}=await read(e.data.file,false)
      return self.postMessage({data:ClosingChecks.inspect(wb,e.data.kind,e.data.scope)})
    }
    const data=await (e.data.action==='scan'?scan(e.data):match(e.data))
    self.postMessage({data})
  } catch(err) {
    const code=err.message==='html'?'html':/password|encrypt|protected/i.test(err.message)?'password':
      err.name==='NotAllowedError'?'permission':err.name==='NotFoundError'?'missing':err.name==='NotReadableError'?'read':'format'
    const msg={html:'실제 내용은 웹 표(HTML)입니다. Excel 통합 문서 형식이 아닙니다.',
      password:'열기 암호가 있어 앱에서 읽을 수 없습니다.',
      permission:'파일 접근 권한을 확인하세요.',missing:'파일 위치를 확인하세요.',
      read:'파일을 읽을 수 없습니다. 다른 프로그램에서 닫고 다시 시도하세요.',
      format:'형식을 읽지 못했습니다. Excel에서 열리는 XLS·XLSX·XLSM 파일을 확인하세요.'}
    self.postMessage({error:msg[code],code})
  }
}
