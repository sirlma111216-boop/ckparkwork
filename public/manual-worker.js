'use strict'
// Read and verify the private workbook inside a disposable worker. Only
// checkboxes identified by the layout reader may differ in a saved copy.
importScripts('vendor/xlsx.full.min.js','forms-package.js','manual-reader.js')
async function read(file){
  const bytes=new Uint8Array(await file.arrayBuffer())
  if(bytes[0]===0x50)OfficePackage.open(bytes)
  else if(bytes[0]!==0xd0||bytes[1]!==0xcf)throw Error('format')
  const book=XLSX.read(bytes,{type:'array',cellFormula:true,cellStyles:true,cellDates:false,cellHTML:false,cellText:false,cellNF:true})
  if(!book?.SheetNames.length)throw Error('empty')
  return book
}
function verify(a,b,edits,source){
  const guard=x=>{if(!x)throw Error('unsafe')}
  const cell=(s,k)=>JSON.stringify([s,k])
  const allowed=new Map(source.rows.map(r=>[cell(r.sheet,r.addr),r.mark]))
  const pending=new Map()
  for(const edit of edits){
    const k=cell(edit.sheet,edit.addr)
    guard(!pending.has(k)&&['☑','□'].includes(edit.raw)&&['☑','□'].includes(allowed.get(k)))
    pending.set(k,edit.raw)
  }
  guard(JSON.stringify(a.SheetNames)===JSON.stringify(b.SheetNames))
  for(const s of a.SheetNames){
    const orig=a.Sheets[s],next=b.Sheets[s]
    for(const addr of new Set([...Object.keys(orig),...Object.keys(next)])){
      if(addr.startsWith('!'))continue
      const key=cell(s,addr),x=orig[addr],y=next[addr]
      if(pending.has(key)){
        guard(x?.v===allowed.get(key)&&y?.v===pending.get(key)&&!x?.f&&!y?.f&&!x?.F&&!y?.F)
        pending.delete(key)
      }else guard(x?.v===y?.v&&x?.f===y?.f&&x?.F===y?.F)
    }
  }
  guard(pending.size===0)
}
self.onmessage=async({data:{file,after,edits}})=>{
  try{
    const wb=await read(file),source=ManualReader.read(wb)
    if(after){
      verify(wb,await read(after),edits,source)
      postMessage({data:true})
    }else postMessage({data:source})
  }catch{
    postMessage({error:after?'체크 칸 이외의 변경이 없는지 검증할 수 없어 원본을 유지했습니다.':
      '인수인계 자료를 읽을 수 없습니다. Excel에서 파일 형식과 열기 권한을 확인하세요.'})
  }
}
