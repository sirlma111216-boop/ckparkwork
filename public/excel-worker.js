'use strict'
importScripts('vendor/xlsx.full.min.js','excel-classify.js','excel-match.js')
importScripts('forms-package.js','rel-index.js','rel-tables.js')

// File bytes and extracted rows stay in this dedicated worker. Return only fixed
// classifications, dates, counts, sheet locations and row/column coordinates.
async function read(file,preview) {
  const bytes=new Uint8Array(await file.arrayBuffer())
  if(!((bytes[0]===0x50&&bytes[1]===0x4b)||(bytes[0]===0xd0&&bytes[1]===0xcf))){
    const head=new TextDecoder().decode(bytes.subarray(0,4096))
    if(/<\s*(?:!doctype\s+html|html|table|head)\b/i.test(head))throw Error('html')
    throw Error('format')
  }
  const wb=XLSX.read(bytes,{type:'array',cellDates:false,cellHTML:false,cellText:false,
    sheetRows:preview?100:0,cellFormula:true,bookVBA:false,bookFiles:false})
  if(!wb.SheetNames.length)throw Error('empty')
  return {wb,bytes}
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
  // Old summary files without a month in the filename otherwise appear in
  // every current month. Keep only real periods from the deposit template.
  if(meta.kind==='monthly'){
    const months=new Set()
    for(const name of wb.SheetNames){
      const s=wb.Sheets[name]
      if(String(s?.A5?.v).replace(/\s/g,'')!=='입금일')continue
      for(const title of [name,s.A1?.v,s.A2?.v]){
        const d=String(title).replace(/\s/g,'').match(/(?:^|\D)((?:19|20|21)\d\d)[년./-](1[012]|0?[1-9])(?!\d)/)
        if(d)months.add(d[1]+'-'+d[2].padStart(2,'0'))
      }
    }
    meta.flowMonths=[...months]
  }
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
self.onmessage=async e=>{
  try {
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
