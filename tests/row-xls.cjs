// Synthetic BIFF8 records only. Run with node --test tests/row-xls.cjs.
'use strict'
const {test}=require('node:test')
const assert=require('node:assert/strict')
const fs=require('node:fs'),path=require('node:path'),vm=require('node:vm')
const XLSX=require('../public/vendor/xlsx.full.min.js')
const worker={self:{},XLSX,Blob,importScripts(){}}
vm.runInNewContext(fs.readFileSync(path.join(__dirname,'../public/forms-xls.js'),'utf8'),worker)

function extract(buf){
  const cfb=XLSX.CFB.read(buf,{type:'buffer'})
  const stream=XLSX.CFB.find(cfb,'/Workbook')
  const b=Buffer.from(stream.content),records=[]
  for(let p=0;p+4<=b.length;){
    const t=b.readUInt16LE(p),n=b.readUInt16LE(p+2)
    if(!t&&!n)break
    records.push({t,p,b:b.subarray(p,p+n+4)})
    p+=n+4
  }
  return {cfb,stream,records}
}
function fixture(){
  const book=XLSX.utils.book_new()
  for(const name of ['일지','보고','보호','행없음']){
    XLSX.utils.book_append_sheet(book,XLSX.utils.aoa_to_sheet([[21],[22],[23]]),name)
  }
  // The bundled writer omits ROW. Give three of the sheets three ROWs,
  // preserving BOUNDSHEET positions while adding the optional records.
  const {cfb,stream,records}=extract(XLSX.write(book,{type:'buffer',bookType:'xls',bookSST:true}))
  const starts=new Map(records.filter(r=>r.t===0x85).map(r=>[r.b.readUInt32LE(4),r.b]))
  let index=0,offset=0,pending=false
  const parts=[],emit=b=>{parts.push(b);offset+=b.length}
  for(const {t,p,b} of records){
    if(starts.has(p)){
      starts.get(p).writeUInt32LE(offset,4)
      index++
      pending=index<4
    }
    if(pending&&t===0x203){
      pending=false
      if(index===3)emit(Buffer.from([0x12,0,2,0,1,0]))
      for(let i=0;i<3;i++){
        const row=Buffer.alloc(20)
        row.writeUInt16LE(0x208,0)
        row.writeUInt16LE(16,2)
        row.writeUInt16LE(i,4)
        row.writeUInt16LE(1,8)
        row.writeUInt16LE(300+i*10,10)
        row[16]=0x42|(i===0?32:0)
        row[17]=1
        emit(row)
      }
    }
    emit(b)
  }
  stream.content=Buffer.concat(parts)
  stream.size=stream.content.length
  return Buffer.from(XLSX.CFB.write(cfb,{type:'buffer',fileType:'cfb'}))
}

test('worker forwards one-based plans while rebasing edits and preserving row formatting',async()=>{
  const input=fixture()
  let result
  worker.postMessage=out=>{result=out}
  await worker.self.onmessage({data:{
    file:new Blob([input]),edits:[{sheet:'일지',addr:'A1',raw:'새 항목'},{sheet:'보고',addr:'A3',raw:90}],
    rowVisibility:[{sheet:'일지',show:[1],hide:[2]},{sheet:'보고',hide:[3]}]
  }})
  assert.ok(result.blob,result.error)
  const buffer=Buffer.from(await result.blob.arrayBuffer())
  const wb=XLSX.read(buffer,{type:'buffer',cellStyles:true})
  assert.equal(wb.Sheets['일지'].A1.v,'새 항목')
  assert.equal(wb.Sheets['일지'].A2.v,22)
  assert.equal(wb.Sheets['보고'].A3.v,90)
  assert.equal(!!wb.Sheets['일지']['!rows'][0].hidden,false)
  assert.equal(wb.Sheets['일지']['!rows'][1].hidden,true)
  assert.equal(wb.Sheets['보고']['!rows'][2].hidden,true)
  const rows=buf=>extract(buf).records.filter(r=>r.t===0x208).map(r=>r.b)
  const expected=rows(input)
  for(const i of [0,1,5])expected[i][16]^=0x20
  assert.deepEqual(rows(buffer),expected)
})
test('visibility-only changes, no-op and default rows',async()=>{
  const before=fixture()
  async function apply(plan){
    const blob=await worker.writeLegacy(new Blob([before]),[],null,[plan])
    return Buffer.from(await blob.arrayBuffer())
  }
  assert.deepEqual(await apply({sheet:'일지',show:[3],hide:[1]}),before)
  assert.deepEqual(await apply({sheet:'행없음',show:[1]}),before)
  const after=await apply({sheet:'일지',show:[1]})
  const workbook=buf=>Buffer.from(extract(buf).stream.content)
  const expected=workbook(before)
  expected[extract(before).records.find(r=>r.t===0x208).p+16]^=0x20
  assert.deepEqual(workbook(after),expected)
  await assert.rejects(apply({sheet:'행없음',hide:[1]}),/row/)
  await assert.rejects(apply({sheet:'보호',show:[1]}),/protected/)
  for(const plan of [{sheet:'일지',show:[1],hide:[1]},{sheet:'보고',show:[0]},{sheet:'보고',hide:[65537]},{sheet:'없음',show:[1]}])
    await assert.rejects(apply(plan),/unsupported/)
})
