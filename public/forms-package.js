// Keep every unedited part, including drawings, printer settings and VBA, byte-for-byte.
// Templates use single-disk, UTF-8, 32-bit Office ZIP packages.
const OfficePackage=(()=>{
  const decoder=new TextDecoder('utf-8',{fatal:true}),encoder=new TextEncoder()
  const view=bytes=>new DataView(bytes.buffer,bytes.byteOffset,bytes.length)
  const u16=(v,i)=>v.getUint16(i,true),u32=(v,i)=>v.getUint32(i,true)
  const put16=(v,i,n)=>v.setUint16(i,n,true),put32=(v,i,n)=>v.setUint32(i,n,true)
  const crcTable=Uint32Array.from({length:256},(_,n)=>{
    for(let i=0;i<8;i++)n=n&1?(n>>>1)^0xedb88320:n>>>1
    return n>>>0
  })
  function crc(bytes){
    let n=-1
    for(const b of bytes)n=crcTable[(b^n)&255]^(n>>>8)
    return (n^-1)>>>0
  }
  const check=condition=>{if(!condition)throw Error('원본의 압축 구조 또는 무결성을 확인할 수 없습니다. Excel에서 새 사본을 저장해 주세요.')}
  function open(bytes){
    const dv=view(bytes),entries=new Map()
    let end=bytes.length-22
    while(end>=0&&end>=bytes.length-65557&&u32(dv,end)!==0x06054b50)end--
    check(end>=0&&u32(dv,end)===0x06054b50&&!u32(dv,end+4))
    let pos=u32(dv,end+16),total=0
    for(let i=0;i<u16(dv,end+10);i++){
      check(u32(dv,pos)===0x02014b50)
      const len=u16(dv,pos+28),name=decoder.decode(bytes.subarray(pos+46,pos+46+len))
      const method=u16(dv,pos+10),packed=u32(dv,pos+20),size=u32(dv,pos+24)
      const local=u32(dv,pos+42)
      check(!entries.has(name)&&!name.startsWith('/')&&!name.split('/').includes('..')&&!name.includes('\\')&&
        !(u16(dv,pos+8)&1)&&[0,8].includes(method)&&u32(dv,local)===0x04034b50)
      const start=local+30+u16(dv,local+26)+u16(dv,local+28)
      check(start+packed<=end&&size<=128*1024*1024)
      total+=size
      check(total<=420*1024*1024)
      entries.set(name,{method,size,crc:u32(dv,pos+16),time:u32(dv,pos+12),body:bytes.subarray(start,start+packed)})
      pos+=46+len+u16(dv,pos+30)+u16(dv,pos+32)
    }
    async function text(name){
      const item=entries.get(name)
      check(item)
      let raw=item.body
      if(item.method){
        const stream=new Blob([raw]).stream().pipeThrough(new DecompressionStream('deflate-raw'))
        raw=new Uint8Array(await new Response(stream).arrayBuffer())
      }
      check(raw.length===item.size&&crc(raw)===item.crc)
      return decoder.decode(raw)
    }
    async function write(name,s){
      const raw=encoder.encode(s)
      return writeBytes(name,raw)
    }
    async function writeBytes(name,raw){
      let packed=raw
      try {
        const stream=new Blob([raw]).stream().pipeThrough(new CompressionStream('deflate-raw'))
        packed=new Uint8Array(await new Response(stream).arrayBuffer())
      }catch{} // Storing edited XML uncompressed is also valid.
      entries.set(name,{method:packed===raw?0:8,crc:crc(raw),size:raw.length,body:packed,time:entries.get(name)?.time||0x00210000})
    }
    function blob(type){
      const parts=[],directory=[]
      let offset=0,bytes=0
      for(const [path,t] of entries){
        const name=encoder.encode(path)
        const local=new Uint8Array(30+name.length),l=view(local)
        put32(l,0,0x04034b50);put16(l,4,20);put16(l,6,0x800);put16(l,8,t.method)
        put32(l,10,t.time);put32(l,14,t.crc);put32(l,18,t.body.length)
        put32(l,22,t.size);put16(l,26,name.length);local.set(name,30)
        const central=new Uint8Array(46+name.length),c=view(central)
        put32(c,0,0x02014b50);put16(c,4,20)
        central.set(local.subarray(4,30),6)
        put32(c,42,offset);central.set(name,46)
        directory.push(central);parts.push(local,t.body)
        offset+=local.length+t.body.length;bytes+=central.length
      }
      const trailer=new Uint8Array(22),e=view(trailer)
      check(offset+bytes<0xffffffff&&entries.size<65535)
      put32(e,0,0x06054b50);put16(e,8,entries.size);put16(e,10,entries.size)
      put32(e,12,bytes);put32(e,16,offset)
      return new Blob([...parts,...directory,trailer],{type})
    }
    return {entries,text,write,writeBytes,blob}
  }
  return {open}
})()
