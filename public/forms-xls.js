// BIFF8 template worker. Only replace existing input records. Preserve XF indexes,
// formulas and all other OLE streams. Never open encrypted or signed workbooks.
'use strict'
importScripts('vendor/xlsx.full.min.js')
const view=b=>new DataView(b.buffer,b.byteOffset,b.byteLength)
const get16=(b,i)=>view(b).getUint16(i,true),get32=(b,i)=>view(b).getUint32(i,true)
const set16=(b,i,v)=>view(b).setUint16(i,v,true),set32=(b,i,v)=>view(b).setUint32(i,v,true)
const check=(ok)=>{if(!ok)throw Error('unsupported')}
function bytes(len,type){
  const b=new Uint8Array(len+4)
  set16(b,0,type);set16(b,2,len)
  return b
}
function join(arr){
  const out=new Uint8Array(arr.reduce((n,x)=>n+x.length,0))
  let at=0
  for(const part of arr){out.set(part,at);at+=part.length}
  return out
}
// Some payroll exporters leave absolute INDEX.rgibRw pointers beyond EOF.
// Rebuild those pointers only if the worksheet's actual DBCELL records and
// their relative ROW/cell pointers independently describe the same row blocks.
function repairIndexes(records,sheets,byOffset,allowRepair=true){
  const stack=[]
  const cellTypes=new Set([0x201,0x203,0x204,0x205,0x27e,0xbd,0xbe,0xfd,0x06])
  for(const rec of records){
    const {t,b,pos}=rec
    if(t===0x809){
      stack.push(sheets.has(pos)&&get16(b,6)===0x10?{blocks:[]}:null)
      continue
    }
    const scope=stack[stack.length-1]
    if(t===0x0a)stack.pop()
    if(!scope)continue
    if(t===0x20b){
      check(!scope.index&&b.length>=20&&(b.length-20)%4===0)
      scope.index=rec
    }
    if(t===0xd7)scope.blocks.push(rec)
    if(t!==0x0a||!scope.index)continue
    const {index,blocks}=scope
    // The field at 16 is ibXF, not part of the DBCELL pointer array.
    check(index.b.length===20+4*blocks.length)
    if(blocks.every((block,i)=>get32(index.b,20+4*i)===block.pos))continue
    check(allowRepair)
    const min=get32(index.b,8),max=get32(index.b,12)
    let lastRow=min-1,lower=index.pos+index.b.length
    for(const block of blocks){
      const count=(block.b.length-8)/2
      check(Number.isInteger(count)&&count>=1&&count<=32)
      let rowPos=block.pos-get32(block.b,4)
      check(rowPos>=lower&&rowPos<block.pos)
      let cellPos
      for(let j=0;j<count;j++){
        const row=byOffset.get(rowPos)
        check(row&&get16(row,0)===0x208&&row.length===20)
        const number=get16(row,4)
        check(number>lastRow&&number<max)
        lastRow=number
        rowPos+=row.length
        cellPos=(j===0?rowPos:cellPos)+get16(block.b,8+2*j)
        const cell=byOffset.get(cellPos)
        check(cellPos>=rowPos&&cellPos<block.pos&&cell&&cellTypes.has(get16(cell,0))&&get16(cell,4)===number)
      }
      lower=block.pos+block.b.length
    }
    // Keep original coordinates here. move() below rebases them after edits.
    blocks.forEach((block,i)=>set32(index.b,20+4*i,block.pos))
  }
}
// When both box symbols exist, the only change needed in a BIFF8 workbook
// is the four-byte LABELSST index. Keep the OLE directory, timestamps, print
// names and unused sectors intact as well. Never assume FAT sectors are
// contiguous. Only use this path for a regular stream with an in-header DIFAT.
function patchBoxes(data,stream,src,patches){
  const shift=get16(data,30),fatCount=get32(data,44)
  check((shift===9||shift===12)&&fatCount>0&&fatCount<=109)
  const size=1<<shift,sector=i=>(i+1)*size
  const used=new Set(),positions=[]
  let id=stream.start
  for(let at=0;at<src.length;at+=size){
    const start=sector(id),fat=Math.floor(id/(size/4))
    check(start+size<=data.length&&fat<fatCount&&!used.has(id))
    used.add(id)
    positions.push(start)
    const stop=Math.min(size,src.length-at)
    for(let i=0;i<stop;i++)check(data[start+i]===src[at+i])
    const table=sector(get32(data,76+fat*4))
    check(table+size<=data.length)
    id=get32(data,table+(id*4)%size)
  }
  check(id===0xfffffffe)
  for(const [offset,index] of patches){
    for(let i=0;i<4;i++){
      const p=offset+i
      data[positions[Math.floor(p/size)]+p%size]=(index>>>(8*i))&255
    }
  }
  return data
}
function applyRowVisibility(records,sheets,plans){
  const pending=new Map()
  for(const {sheet,show=[],hide=[]} of plans){
    for(const hidden of [true,false])for(const r of hidden?hide:show){
      check(Number.isInteger(r)&&r>=1&&r<=65536)
      if(!pending.has(sheet))pending.set(sheet,new Map())
      const rows=pending.get(sheet)
      check(!rows.has(r)||rows.get(r)===hidden)
      rows.set(r,hidden)
    }
  }
  if(!pending.size)return false
  let changed=false
  const stack=[]
  for(const {t,b,pos} of records){
    if(t===0x809){
      const name=sheets.get(pos)
      stack.push(pending.has(name)&&get16(b,6)===0x10?{name,rows:pending.get(name)}:null)
      continue
    }
    const scope=stack[stack.length-1]
    if(t===0x0a)stack.pop()
    if(!scope)continue
    const {name,rows}=scope
    if(t===0x12&&get16(b,4))throw Error('protected')
    if(t===0x225)scope.defaultHidden=!!(get16(b,4)&2)
    if(t===0x208){
      check(b.length===20)
      const r=get16(b,4)+1
      if(!rows.has(r))continue
      // BIFF8 ROW.fDyZero is one bit. Do not overwrite the height, outline or XF.
      const next=rows.get(r)?b[16]|0x20:b[16]&~0x20
      if(next!==b[16]){b[16]=next;changed=true}
      rows.delete(r)
    }
    if(t===0x0a){
      // An omitted ROW inherits the default. Never invent row blocks or DBCELL offsets.
      for(const hidden of rows.values())if(hidden!==!!scope.defaultHidden)throw Error('row')
      pending.delete(name)
    }
  }
  check(!pending.size)
  return changed
}
async function writeLegacy(file,edits=[],copyTo,rowVisibility=[]){
  if(copyTo)throw Error('copy')
  const data=new Uint8Array(await file.arrayBuffer())
  const cfb=XLSX.CFB.read(data,{type:'array'})
  check(!cfb.FullPaths.some(x=>/DigitalSignature|EncryptedPackage|EncryptionInfo/i.test(x)))
  const stream=XLSX.CFB.find(cfb,'/Workbook')
  check(stream)
  const src=new Uint8Array(stream.content)
  check(get16(src,0)===0x809&&get16(src,4)===0x600)
  const records=[],byOffset=new Map(),sheets=new Map(),offsets=new Map()
  let pos=0,sst=null,tail=0
  while(pos+4<=src.length){
    const t=get16(src,pos),n=get16(src,pos+2)
    if(t===0&&n===0)break
    check(pos+n+4<=src.length&&t!==0x2f&&records.length<900000)
    const b=src.slice(pos,pos+4+n)
    if(t===0x85){
      const length=b[10],stride=b[11]&1?2:1
      let name=''
      for(let i=0;i<length;i++)name+=String.fromCharCode(stride===2?get16(b,12+2*i):b[12+i])
      sheets.set(get32(b,4),name)
    }
    if(t===0xfc){sst=b;tail=records.length}
    if(t===0x3c&&sst&&tail+1===records.length)tail++
    byOffset.set(pos,b)
    records.push({t,b,pos})
    pos+=b.length
  }
  const rowsChanged=applyRowVisibility(records,sheets,rowVisibility)
  if(!edits.length&&!rowsChanged)return verifiedLegacy(data,edits)
  const isBox=v=>v==='□'||v==='☑'
  const boxes=edits.length>0&&edits.every(e=>isBox(e.raw))
  const boxIds=new Map(),sources=new Set(),patches=[]
  if(boxes){
    check(sst)
    const list=XLSX.read(data,{type:'array',cellText:false,cellFormula:false,cellHTML:false,sheetRows:1}).Strings
    check(list.length===get32(sst,8))
    list.forEach(({t,r},i)=>{
      if(isBox(t)&&r===t){
        sources.add(i)
        boxIds.set(t,i)
      }
    })
  }
  repairIndexes(records,sheets,byOffset,!boxes)
  const changes=new Map()
  for(const e of edits){
    const p=XLSX.utils.decode_cell(e.addr)
    check(p.c<256&&p.r<65536)
    const key=e.sheet+'!'+e.addr
    check(!boxes||!changes.has(key))
    changes.set(key,e)
  }
  let sheet='',protectedSheet=false
  const strings=[]
  function valueRecord(r,c,xf,raw){
    let b
    if(raw===''||raw==null)b=bytes(6,0x201)
    else if(typeof raw==='number'&&Number.isFinite(raw)){
      b=bytes(14,0x203)
      view(b).setFloat64(10,raw,true)
    }else{
      check(sst&&typeof raw==='string'&&raw.length<=4000)
      b=bytes(10,0xfd)
      if(boxes&&boxIds.has(raw))set32(b,10,boxIds.get(raw))
      else{
        const index=get32(sst,8)+strings.length
        set32(b,10,index)
        if(boxes)boxIds.set(raw,index)
        const part=bytes(3+raw.length*2,0x3c)
        set16(part,4,raw.length);part[6]=1
        for(let j=0;j<raw.length;j++)set16(part,7+2*j,raw.charCodeAt(j))
        strings.push(part)
      }
    }
    set16(b,4,r);set16(b,6,c);set16(b,8,xf)
    return b
  }
  const editable=new Set([0x201,0x203,0x27e,0xbd,0xbe,0xfd,0x205,0x204])
  let stringDelta=0
  for(const rec of records){
    const {b,t,pos}=rec
    if(sheets.has(pos)){sheet=sheets.get(pos);protectedSheet=false}
    if(t===0x0a)sheet=''
    if(!sheet)continue
    if(t===0x12&&get16(b,4))protectedSheet=true
    if(t===0x5f&&!boxes&&edits.length)set16(b,4,1)
    if(!editable.has(t))continue
    const row=get16(b,4),col=get16(b,6),multi=t===0xbe||t===0xbd
    const last=multi?get16(b,b.length-2):col
    check(last<256&&last>=col)
    const key=c=>sheet+'!'+XLSX.utils.encode_cell({r:row,c})
    let touched=false
    for(let c=col;c<=last;c++)if(changes.has(key(c))){touched=true;break}
    if(!touched)continue
    check(!protectedSheet)
    const group=[]
    for(let c=col;c<=last;c++){
      const at=8+(c-col)*(t===0xbd?6:2),xf=get16(b,at)
      const edit=changes.get(key(c))
      if(edit){
        if(boxes)check(t===0xfd&&b.length===14&&sources.has(get32(b,10)))
        const next=valueRecord(row,c,xf,edit.raw)
        if(boxes)patches.push([pos+10,get32(next,10)])
        stringDelta+=Number(get16(next,0)===0xfd)-Number(t===0xfd)
        group.push(next)
        changes.delete(key(c))
      }else{
        check(multi)
        const single=bytes(t===0xbd?10:6,t===0xbd?0x27e:0x201)
        set16(single,4,row);set16(single,6,c)
        single.set(b.subarray(at,at+(t===0xbd?6:2)),8)
        group.push(single)
      }
    }
    rec.out=join(group)
  }
  if(changes.size)throw Error('position')
  if(boxes&&!rowsChanged&&!strings.length&&stream.storage==='fat'&&!get32(data,72)){
    return verifiedLegacy(patchBoxes(data,stream,src,patches),edits)
  }
  if(sst){
    set32(sst,4,Math.max(get32(sst,4)+stringDelta,get32(sst,8)+strings.length))
    set32(sst,8,get32(sst,8)+strings.length)
  }
  // Rebase absolute worksheet and block offsets and relative row offsets.
  const chunks=[]
  let length=0
  for(const [i,r] of records.entries()){
    offsets.set(r.pos,length)
    if(r.t===0xff&&strings.length)continue // ExtSST is an optional accelerator.
    const next=r.out||r.b
    chunks.push(next);length+=next.length
    if(i===tail)for(const s of strings){chunks.push(s);length+=s.length}
  }
  const move=p=>{check(offsets.has(p));return offsets.get(p)}
  for(const {t,b,pos} of records){
    if(t===0x85)set32(b,4,move(get32(b,4)))
    if(t===0x20b){
      for(let i=16;i+4<=b.length;i+=4){
        const address=get32(b,i)
        if(address)set32(b,i,move(address))
      }
    }
    if(t===0xd7&&get32(b,4)){
      const first=pos-get32(b,4)
      set32(b,4,move(pos)-move(first))
      let start=first+byOffset.get(first).length
      for(let i=8;i+2<=b.length;i+=2){
        const next=start+get16(b,i)
        const diff=move(next)-move(start)
        check(diff>=0&&diff<=65535)
        set16(b,i,diff);start=next
      }
    }
  }
  stream.content=join(chunks)
  stream.size=stream.content.length
  return verifiedLegacy(XLSX.CFB.write(cfb,{type:'array',fileType:'cfb'}),edits)
}
function verifiedLegacy(result,edits){
  const reopened=XLSX.read(result,{type:'array',cellDates:false,cellText:false})
  for(const e of edits){
    const value=reopened.Sheets[e.sheet]?.[e.addr]?.v??''
    check(String(value)===String(e.raw))
  }
  return new Blob([new Uint8Array(result)],{type:'application/vnd.ms-excel'})
}
self.onmessage=async({data})=>{
  try{postMessage({blob:await writeLegacy(data.file,data.edits,data.copyTo,data.rowVisibility)})}
  catch(err){
    const msg=err.message==='copy'?'구형 XLS에서는 시트 복제를 지원하지 않습니다.':
      err.message==='row'?'구형 XLS에 해당 행의 표시 설정이 없어 변경할 수 없습니다.':
      err.message==='protected'?'보호된 시트는 변경할 수 없습니다.':
      err.message==='position'?'원본에 없는 셀이거나 수식으로 보호된 칸이 포함되어 있습니다.':'이 XLS 문서는 형식을 안전하게 유지하기 어렵습니다.'
    postMessage({error:msg+' Excel에서 XLSX 사본으로 저장한 뒤 선택해 주세요.'})
  }
}
