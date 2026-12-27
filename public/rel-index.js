// Local metadata only. A workbook reference is a label, never a URL to fetch.
;(()=>{
  'use strict'
  const normalize=v=>String(v??'').normalize('NFC').toLowerCase()
  function filename(raw){
    let s=String(raw).replace(/&amp;/g,'&').replace(/&apos;/g,"'").replace(/&quot;/g,'"')
    try{s=decodeURIComponent(s)}catch{}
    return normalize(s.split(/[\\/\u0000-\u001f]/).pop())
  }
  function attr(tag,k){
    return tag.match(new RegExp('(?:^|\\s)(?:\\w+:)?'+k+'\\s*=\\s*(["\\x27])(.*?)\\1','i'))?.[2]||''
  }
  function tags(xml,name){
    return xml.match(new RegExp('<(?:\\w+:)?'+name+'\\b[^>]*>','ig'))||[]
  }
  async function external(bytes){
    const names=[]
    if(bytes[0]===0x50){
      const pkg=OfficePackage.open(bytes)
      if(![...pkg.entries.keys()].some(k=>k.startsWith('xl/externalLinks/')))return names
      const doc=await pkg.text('xl/workbook.xml')
      const rels=tags(await pkg.text('xl/_rels/workbook.xml.rels'),'Relationship')
      for(const tag of tags(doc,'externalReference')){
        const rel=rels.find(t=>attr(t,'Id')===attr(tag,'id')&&attr(t,'Type').endsWith('/externalLink'))
        const part=attr(rel||'','Target').match(/^(?:\/xl\/)?externalLinks\/(externalLink\d+\.xml)$/i)
        const path=part&&'xl/externalLinks/_rels/'+part[1]+'.rels'
        const items=path&&pkg.entries.has(path)?tags(await pkg.text(path),'Relationship').filter(t=>attr(t,'Type').endsWith('/externalLinkPath')):[]
        names.push(items.length===1?filename(attr(items[0],'Target')):'')
      }
    }else if(bytes[0]===0xd0){
      const file=XLSX.CFB.read(bytes,{type:'array'})
      const data=XLSX.CFB.find(file,'Workbook')?.content
      if(!data)return names
      const u=i=>data[i]+256*data[i+1]
      for(let i=0;i+4<=data.length;){
        const type=u(i),len=u(i+2)
        if(type===10||i+4+len>data.length)break
        if(type===0x1ae&&len>=5){
          const count=u(i+6),wide=data[i+8]&1
          if(count>=1&&count<256&&5+count*(wide+1)<=len){
            let s=''
            for(let j=i+9;j<i+9+count*(wide+1);j+=wide+1)s+=String.fromCharCode(wide?u(j):data[j])
            names.push(filename(s))
          }
        }
        i+=4+len
      }
    }
    return names
  }
  self.RelIndex={filename,external}
})()
