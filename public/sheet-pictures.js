// Local preview of picture-only sheets. Accept raster image records only;
// never follow external relationships, execute macros or interpret SVG/HTML.
;(()=>{
  'use strict'
  const limit=16*1024*1024
  const data=b=>new DataView(b.buffer,b.byteOffset,b.byteLength)
  const assert=ok=>{if(!ok)throw Error('picture')}
  function raster(b){
    assert(b.length>32&&b.length<=limit)
    const v=data(b)
    const size=(w,h)=>assert(w>0&&h>0&&w<=12000&&h<=12000&&w*h<=24000000)
    if(v.getUint32(0)===0x89504e47&&v.getUint32(4)===0x0d0a1a0a){
      assert(v.getUint32(8)===13&&v.getUint32(12)===0x49484452&&v.getUint32(b.length-8)===0x49454e44)
      size(v.getUint32(16),v.getUint32(20))
      return 'image/png'
    }
    assert(v.getUint16(0)===0xffd8&&v.getUint16(b.length-2)===0xffd9)
    for(let i=2;i+9<b.length;){
      assert(b[i++]===255)
      while(b[i]===255)i++
      const tag=b[i++],len=v.getUint16(i)
      assert(len>=2&&i+len<=b.length&&tag!==0xda)
      if([0xc0,0xc1,0xc2].includes(tag)){
        assert(len>=8)
        size(v.getUint16(i+5),v.getUint16(i+3))
        return 'image/jpeg'
      }
      i+=len
    }
    throw Error('jpeg')
  }
  async function ooxml(bytes,wb,add){
    const zip=OfficePackage.open(bytes)
    // Restrict relationships to package-local, conventional Office part names.
    const read=async(path,max)=>{
      const entry=zip.entries.get(path)
      assert(entry&&entry.size<=max)
      if(!entry.method){assert(entry.body.length===entry.size);return entry.body}
      const out=new Uint8Array(entry.size)
      const reader=new Blob([entry.body]).stream().pipeThrough(new DecompressionStream('deflate-raw')).getReader()
      let at=0
      try{
        for(;;){
          const {value,done}=await reader.read()
          if(done)break
          out.set(value,at)
          at+=value.length
        }
      }finally{await reader.cancel()}
      assert(at===out.length)
      return out
    }
    const xml=async path=>new TextDecoder().decode(await read(path,512*1024))
    const related=async(path,match)=>{
      const links=new Map()
      for(const [node] of (await xml(path)).matchAll(/<Relationship\b[^>]*>/g)){
        if(/TargetMode\s*=/i.test(node))continue
        const id=node.match(/\bId="(rId\d+)"/)?.[1],target=node.match(/\bTarget="([^"]+)"/)?.[1]
        const name=target?.match(match)?.[1]
        if(id&&name)links.set(id,'xl/'+name)
      }
      return links
    }
    let tab
    for(const [idx,name] of wb.SheetNames.entries()){
      const part='xl/worksheets/_rels/sheet'+(idx+1)+'.xml.rels'
      if(!zip.entries.has(part))continue
      const drawings=await related(part,/^(?:\.\.\/|\/xl\/)(drawings\/drawing\d+\.xml)$/)
      for(const drawing of drawings.values()){
        assert(!tab||tab===name)
        tab=name
        const images=await related(drawing.replace('/drawings/','/drawings/_rels/')+'.rels',/^(?:\.\.\/|\/xl\/)(media\/image\d+\.(?:png|jpe?g))$/i)
        const seen=new Set()
        for(const [,id] of (await xml(drawing)).matchAll(/\br:embed="(rId\d+)"/g)){
          const file=images.get(id)
          if(!file||seen.has(file))continue
          seen.add(file)
          const image=await read(file,limit)
          add(name,image,/\.png$/i.test(file)?'image/png':'image/jpeg')
        }
      }
    }
  }
  function legacy(bytes,wb,add){
    const cfb=XLSX.CFB.read(bytes,{type:'array'})
    const content=XLSX.CFB.find(cfb,'/Workbook')?.content
    assert(content&&content.length<=32*1024*1024)
    const stream=new Uint8Array(content)
    const v=data(stream),parts=[],drawings=new Set()
    let collecting=false,n=0,index=-1
    for(let i=0;i+4<=stream.length;){
      const type=v.getUint16(i,true),len=v.getUint16(i+2,true)
      i+=4
      assert(i+len<=stream.length)
      if(type===0x809&&len>=4&&v.getUint16(i+2,true)===16)index++
      if(type===0xec)drawings.add(index)
      if(type!==0x3c)collecting=type===0xeb
      if(collecting){
        n+=len
        assert(n<=24*1024*1024&&parts.length<5000)
        parts.push(stream.subarray(i,i+len))
      }
      i+=len
    }
    if(drawings.size!==1)return
    const name=wb.SheetNames[[...drawings][0]]
    const raw=new Uint8Array(n),d=data(raw)
    let pos=0
    for(const part of parts){raw.set(part,pos);pos+=part.length}
    // OfficeArtDggContainer > BStoreContainer > FBSE > embedded Blip.
    // Skip count, location and filename metadata; never scan for magic bytes.
    function records(i,end,depth){
      while(i+8<=end){
        const id=d.getUint16(i+2,true),len=d.getUint32(i+4,true),start=i+8
        i=start+len
        assert(i<=end)
        if(depth<2&&id===0xf000+depth)records(start,i,depth+1)
        if(depth!==2||id!==0xf007||len<44)continue
        const p=start+36+raw[start+33]
        assert(p+8<=i)
        const kind=d.getUint16(p+2,true),instance=d.getUint16(p,true)>>>4
        const png=kind===0xf01e
        if(!png&&kind!==0xf01d)continue
        const offset=p+8+(instance%2?33:17),stop=p+8+d.getUint32(p+4,true)
        assert(offset<stop&&stop<=i)
        add(name,raw.subarray(offset,stop),png?'image/png':'image/jpeg')
      }
    }
    records(0,n,0)
  }
  async function read(bytes,wb){
    const out=[]
    let total=0
    try{
      if(bytes.length>32*1024*1024||!wb.SheetNames.length||wb.SheetNames.length>256||wb.Workbook?.Sheets?.some(s=>s.Hidden))return []
      const add=(sheet,b,type)=>{
        total+=b.length
        assert(sheet&&out.length<12&&total<=24*1024*1024&&type===raster(b))
        out.push({sheet,blob:new Blob([b],{type})})
      }
      if(bytes[0]===80&&bytes[1]===75)await ooxml(bytes,wb,add)
      else if(bytes[0]===0xd0&&bytes[1]===0xcf)legacy(bytes,wb,add)
      return out
    }catch{return []}
  }
  self.SheetPictures={read}
})()
