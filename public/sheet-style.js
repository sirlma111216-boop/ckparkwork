// Local worksheet appearance, independent from the save path. Only fixed
// CSS tokens, bounded numbers and hex colors can cross the worker boundary.
;(()=>{
  'use strict'
  const clamp=(n,min,max)=>Math.min(max,Math.max(min,n))
  const px=n=>Math.round(n*4/3)
  const fonts=new Set(['맑은 고딕','맑은 고딕 Semilight','굴림체','굴림','돋움체','돋움','바탕체','바탕','궁서체','궁서','함초롬돋움','나눔고딕','나눔명조','Arial','Calibri','Cambria','Times New Roman','Tahoma','Verdana','Malgun Gothic','Dotum','Gulim','GulimChe','Batang','Aptos','Aptos Narrow','Arial Narrow','Courier New'])
  const palette=('000000 FFFFFF FF0000 00FF00 0000FF FFFF00 FF00FF 00FFFF '+
    '000000 FFFFFF FF0000 00FF00 0000FF FFFF00 FF00FF 00FFFF 800000 008000 000080 808000 800080 008080 C0C0C0 808080 '+
    '9999FF 993366 FFFFCC CCFFFF 660066 FF8080 0066CC CCCCFF 000080 FF00FF FFFF00 00FFFF 800080 800000 008080 0000FF '+
    '00CCFF CCFFFF CCFFCC FFFF99 99CCFF FF99CC CC99FF FFCC99 3366FF 33CCCC 99CC00 FFCC00 FF9900 FF6600 666699 969696 '+
    '003366 339966 003300 333300 993300 993366 333399 333333').split(' ')
  const sides=['left','right','top','bottom']
  const strokes=['','1px solid','2px solid','1px dashed','1px dotted','3px solid','3px double','1px dotted','2px dashed','1px dashed','2px dashed','1px dashed','2px dashed','2px dashed']
  const names=['none','thin','medium','dashed','dotted','thick','double','hair','mediumDashed','dashDot','mediumDashDot','dashDotDot','mediumDashDotDot','slantDashDot']
  const clean=s=>typeof s==='string'&&/^(?:[\da-f]{2})?[\da-f]{6}$/i.test(s)?s.slice(-6):''
  const color=(v,themes,colors)=>{
    if(!v||v.auto)return ''
    // SheetJS resolves some tinted theme colors in place. Never tint these twice.
    const rgb=clean(v.rgb)
    if(rgb)return '#'+rgb
    const base=clean(themes?.[v.theme]?.rgb)||clean(colors?.[v.indexed])
    if(!base)return ''
    const tint=clamp(+v.tint||0,-1,1)
    return '#'+base.match(/../g).map(s=>{
      const n=parseInt(s,16)
      return Math.round(n+(tint>0?255-n:n)*tint).toString(16).padStart(2,'0')
    }).join('')
  }
  function css(f,align,bg,lines,ink){
    const out=[]
    if(fonts.has(f?.name))out.push('font-family:'+f.name+',sans-serif')
    if(+f?.sz>0)out.push('font-size:'+clamp(px(f.sz),8,72)+'px')
    if(f?.bold)out.push('font-weight:700')
    if(f?.italic)out.push('font-style:italic')
    if(f?.underline||f?.strike)out.push('text-decoration:'+(f.underline?'underline':'')+(f.strike?' line-through':''))
    if(ink)out.push('color:'+ink)
    if(bg)out.push('background-color:'+bg)
    const h=align?.horizontal,v=align?.vertical
    if(['left','center','right','justify'].includes(h))out.push('text-align:'+h)
    if(h==='centerContinuous')out.push('text-align:center')
    if(['top','bottom','center'].includes(v))out.push('vertical-align:'+(v==='center'?'middle':v))
    if(align?.wrapText)out.push('white-space:pre-wrap','overflow-wrap:anywhere')
    if(+align?.indent>0)out.push('padding-'+(h==='right'?'right':'left')+':'+clamp(Math.round(align.indent*12),1,100)+'px')
    if(lines)out.push(...lines)
    return out.length?out.join(';')+';':''
  }
  const side=(i,k,ink)=>'border-'+sides[i]+':'+strokes[k]+' '+(ink||'#000000')
  // Korean UI fonts have wider digit metrics than the SheetJS default.
  const mdw=font=>Math.round(clamp((+font?.sz||11)*(/[\uac00-\ud7af]|Gulim|Dotum|Batang|Malgun/.test(font?.name||'')?0.82:0.67),5,22))
  function dimensions(ws,digit){
    const widths={},heights={}
    const rows=ws?.['!rows']||[],cols=ws?.['!cols']||[]
    for(let i=0;i<Math.min(cols.length,16384);i++){
      const col=cols[i],w=col?.width*digit||col?.wch*digit+5||col?.wpx
      if(w>0)widths[i]=clamp(Math.round(w),1,1500)
    }
    for(let i=0;i<Math.min(rows.length,150000);i++){
      const h=px(rows[i]?.hpt)||rows[i]?.hpx
      if(h>0)heights[i]=clamp(Math.round(h),1,600)
    }
    return {widths,heights}
  }
  // Keep tall, mostly empty but formatted sheets local to the worker.
  // Each tile holds packed format/coordinate pairs, not an object for every
  // address or a full rectangular array. Only a requested tile is expanded.
  function cellFormats(){
    const tiles=new Map()
    let local={},count=0
    const bucket=(r,c)=>Math.floor(r/180)+':'+Math.floor(c/40)
    const point=(r,c)=>(r%180)*40+c%40
    const pack=(addr,index)=>{
      const {r,c}=XLSX.utils.decode_cell(addr)
      if(r<0||r>=1048576||c<0||c>=16384)return
      const id=bucket(r,c)
      if(!tiles.has(id))tiles.set(id,[])
      tiles.get(id).push((index<<13)|point(r,c))
    }
    function add(addr,index){
      if(++count===60001){
        for(const key in local)pack(key,local[key])
        local=null
      }
      if(count>60000)pack(addr,index)
      else local[addr]=index
    }
    function get(addr){
      if(count<=60000)return local[addr]
      const {r,c}=XLSX.utils.decode_cell(addr)
      const block=tiles.get(bucket(r,c))
      if(!block)return
      const pos=point(r,c)
      for(let i=block.length-1;i>=0;i--)if((block[i]&8191)===pos)return block[i]>>>13
    }
    function styleTile(id){
      const result={},block=tiles.get(id)
      if(!block)return result
      const [row,col]=id.split(':').map(Number)
      for(const code of block){
        const pos=code&8191
        const addr=XLSX.utils.encode_cell({r:row*180+Math.floor(pos/40),c:col*40+pos%40})
        result[addr]=code>>>13
      }
      return result
    }
    return {get,add,output:()=>count<=60000?{cells:local}:{cells:{},styleBlocks:[...tiles.keys()],styleTile}}
  }
  function finish(ws,styles,cells,digit){
    const out=styles.slice(),merged=new Map()
    // A merged range stores its right/bottom edges in the outer cells,
    // not necessarily in its top-left anchor. Preserve all four sides.
    for(const {s,e} of (ws?.['!merges']||[]).slice(0,20000)){
      const at=(c,r)=>XLSX.utils.encode_cell({c,r})
      const anchor=at(s.c,s.r),a=cells.get(anchor)||0,b=cells.get(at(e.c,s.r))||0,d=cells.get(at(s.c,e.r))||0
      if(b===a&&d===a)continue
      const key=a+','+b+','+d
      if(!merged.has(key)){
        const right=b!==a&&styles[b]?.match(/border-right:[^;]+;/)?.[0]
        const bottom=d!==a&&styles[d]?.match(/border-bottom:[^;]+;/)?.[0]
        const extra=(right||'')+(bottom||'')
        if(!extra)continue
        merged.set(key,out.length)
        out.push((styles[a]||'')+extra)
      }
      cells.add(anchor,merged.get(key))
    }
    return {styles:out,...cells.output(),...dimensions(ws,digit),approvals:[]}
  }

  // Bounded readers for specific Office XML tags. Never insert markup, links,
  // scripts, pictures or XML fragments from the workbook into the page.
  function attr(tag,name){
    return tag?.match(new RegExp('\\s'+name+'\\s*=\\s*["\\x27]([^"\\x27<>]*)["\\x27]'))?.[1]
  }
  async function xml(pkg,path,max=4*1024*1024){
    if(!pkg.entries.has(path)||pkg.entries.get(path).size>max)return ''
    const text=await pkg.text(path)
    return /<!DOCTYPE/i.test(text)?'':text
  }
  async function rels(pkg,path){
    const n=path.lastIndexOf('/')+1,dir=path.slice(0,n)
    const source=await xml(pkg,dir+'_rels/'+path.slice(n)+'.rels')
    const result=new Map()
    for(const [tag] of source.matchAll(/<(?:\w+:)?Relationship\b[^<>]*>/g)){
      const id=attr(tag,'Id'),target=attr(tag,'Target')
      if(!id||!target||attr(tag,'TargetMode')==='External'||target.includes(':'))continue
      const url=new URL(target,'https://sheet.invalid/'+path)
      if(url.origin==='https://sheet.invalid')result.set(id,url.pathname.slice(1))
    }
    return result
  }
  function formats(wb,source){
    const s=wb.Styles||{},themes=wb.Themes?.themeElements?.clrScheme
    const colors=palette.slice(),list=source.match(/<(?:\w+:)?indexedColors\b[^>]*>([\s\S]*?)<\/(?:\w+:)?indexedColors>/)?.[1]
    if(list){
      let idx=0
      for(const [tag] of list.matchAll(/<(?:\w+:)?rgbColor\b[^<>]*>/g)){
        if(idx>=64)break
        colors[idx++]=clean(attr(tag,'rgb'))
      }
    }
    const tone=x=>color(x,themes,colors)
    const borders=[]
    for(const [block] of source.matchAll(/<(?:\w+:)?border\b[^<>]*?(?:\/>|>[\s\S]*?<\/(?:\w+:)?border>)/g)){
      const lines=[]
      for(const [tag,name] of block.matchAll(/<(?:\w+:)?(left|right|top|bottom)\b[^<>]*?(?:\/>|>[\s\S]*?<\/(?:\w+:)?\1>)/g)){
        const k=names.indexOf(attr(tag,'style'))
        if(k<1)continue
        const v=tag.match(/<(?:\w+:)?color\b[^<>]*>/)?.[0]
        lines.push(side(sides.indexOf(name),k,tone({rgb:attr(v,'rgb'),theme:attr(v,'theme'),indexed:attr(v,'indexed'),tint:attr(v,'tint')})))
      }
      borders.push(lines)
      if(borders.length>=65536)break
    }
    return (s.CellXf||[]).slice(0,65536).map(x=>{
      const f=s.Fonts?.[x.fontId],fill=s.Fills?.[x.fillId]
      return css(f,x.alignment,fill?.patternType==='solid'?tone(fill.fgColor):'',borders[x.borderId],tone(f?.color))
    })
  }

  // Some forms carry a signature box as an embedded EMF. Read only literal
  // EXTTEXTOUTW role labels in a single row. Never execute drawing records.
  async function roles(item){
    if(!item||item.size>512*1024)return []
    let bytes=item.body
    if(item.method){
      const reader=new Blob([bytes]).stream().pipeThrough(new DecompressionStream('deflate-raw')).getReader()
      bytes=new Uint8Array(item.size)
      let n=0
      for(;;){
        const {done,value}=await reader.read()
        if(done)break
        if(n+value.length>bytes.length){await reader.cancel();return []}
        bytes.set(value,n);n+=value.length
      }
      if(n!==bytes.length)return []
    }
    const v=new DataView(bytes.buffer,bytes.byteOffset,bytes.byteLength),u=i=>v.getUint32(i,true)
    if(bytes.length<88||u(0)!==1||u(40)!==0x464d4520)return []
    const entries=[]
    for(let i=0;i+8<=bytes.length;){
      const type=u(i),size=u(i+4)
      if(size<8||size%4||i+size>bytes.length)return []
      if(type===84&&size>=76){
        const n=u(i+44),pos=u(i+48)
        if(n>18||pos<76||pos+2*n>size||entries.length>=12)return []
        const text=new TextDecoder('utf-16le').decode(bytes.subarray(i+pos,i+pos+2*n)).trim()
        if(!/^[가-힣 ]{1,12}$/.test(text))return []
        entries.push({x:u(i+36),y:u(i+40),text})
      }
      i+=size
    }
    if(entries.length<2||entries.some(e=>Math.abs(e.y-entries[0].y)>6)||
       !entries.some(e=>/담당|과장|결재|부장|대표|이사|원장|팀장|확인|관리자|작성/.test(e.text)))return []
    return entries.sort((a,b)=>a.x-b.x).map(e=>e.text)
  }
  async function signatures(pkg,path,source,render){
    const ref=attr(source.match(/<(?:\w+:)?drawing\b[^<>]*>/)?.[0],'r:id')
    if(!ref)return []
    const drawing=(await rels(pkg,path)).get(ref)
    if(!drawing)return []
    const text=await xml(pkg,drawing,1024*1024),files=await rels(pkg,drawing),items=[]
    let scanned=0
    for(const [chunk] of text.matchAll(/<xdr:(one|two)CellAnchor\b[^>]*>[\s\S]*?<\/xdr:\1CellAnchor>/g)){
      if(++scanned>16)break
      const file=files.get(attr(chunk.match(/<a:blip\b[^<>]*>/)?.[0],'r:embed'))
      if(!/\.emf$/i.test(file))continue
      const labels=await roles(pkg.entries.get(file))
      if(!labels.length)continue
      const val=(name,part=chunk)=>+part.match(new RegExp('<xdr:'+name+'>(\\d+)</xdr:'+name+'>'))?.[1]
      const c=val('col'),r=val('row'),x=Math.round(val('colOff')/9525),y=Math.round(val('rowOff')/9525)
      const ext=chunk.match(/<xdr:ext\b[^<>]*>/)?.[0],to=chunk.match(/<xdr:to>[\s\S]*?<\/xdr:to>/)?.[0]
      let width=Math.round(attr(ext,'cx')/9525),height=Math.round(attr(ext,'cy')/9525)
      if(to){
        const lastC=val('col',to),lastR=val('row',to)
        if(!(c>=0&&c<=16383&&r>=0&&r<1048576&&lastC>=c&&lastC<=c+48&&lastR>=r&&lastR<=r+40))continue
        width=Math.round(val('colOff',to)/9525)-x
        height=Math.round(val('rowOff',to)/9525)-y
        for(let j=c;j<lastC;j++)width+=render.widths[j]||72
        for(let j=r;j<lastR;j++)height+=render.heights[j]||20
      }
      if(!(c<=16383&&r<1048576&&x<=1500&&y<=600&&width>=60&&width<=1500&&height>=20&&height<=600))continue
      let endC=c,endR=r
      for(let w=0;w+1<width+x&&endC<c+48;)w+=render.widths[endC++]||72
      for(let h=0;h+1<height+y&&endR<r+40;)h+=render.heights[endR++]||20
      items.push({c,r,endC,endR,labels,x,y,width,height})
    }
    return items
  }
  async function ooxml(bytes,wb){
    const pkg=OfficePackage.open(bytes),relations=await rels(pkg,'xl/workbook.xml')
    const styleText=await xml(pkg,'xl/styles.xml',12*1024*1024)
    const styles=formats(wb,styleText)
    const digit=mdw(wb.Styles?.Fonts?.[0])
    return async name=>{
      const ws=wb.Sheets[name],index=wb.SheetNames.indexOf(name)
      const path=relations.get(wb.Workbook?.Sheets?.[index]?.id)||'xl/worksheets/sheet'+(index+1)+'.xml'
      let source='',integrityError=false
      try{source=await xml(pkg,path,32*1024*1024)}catch{integrityError=true}
      const cells=cellFormats()
      let count=0
      for(const [tag] of source.matchAll(/<(?:\w+:)?c\b[^<>]*>/g)){
        if(++count>900000)break
        const addr=tag.match(/\sr\s*=\s*["']([A-Z]{1,3}[1-9]\d{0,6})["']/)?.[1]
        const style=+tag.match(/\ss\s*=\s*["'](\d+)["']/)?.[1]
        if(addr&&style<styles.length)cells.add(addr,style)
      }
      const out=finish(ws,styles,cells,digit)
      if(integrityError)out.integrityError=true
      if(!source||!styleText||count>900000)out.limited=true
      try{out.approvals=await signatures(pkg,path,source,out)}catch{}
      return out
    }
  }

  // BIFF8 stores style indexes alongside LABELSST, NUMBER, FORMULA and
  // packed RK/BLANK records. Parse in place; no write or reserialization.
  function biff(bytes,wb){
    const packageFile=XLSX.CFB.read(bytes,{type:'array'})
    const stream=XLSX.CFB.find(packageFile,'/Workbook')?.content
    if(!stream)return
    const raw=stream instanceof Uint8Array?stream:new Uint8Array(stream)
    const view=new DataView(raw.buffer,raw.byteOffset,raw.byteLength)
    const u16=k=>view.getUint16(k,true),u32=k=>view.getUint32(k,true)
    if(u16(0)!==0x809||u16(4)!==0x600)return
    const sheets=[],fontList=[],xfs=[],colors=palette.slice()
    for(let i=0;i+4<=raw.length;){
      const type=u16(i),len=u16(i+2),p=i+4
      i=p+len
      if(type===0x0a)break
      if(type===0x2f||i>raw.length)return
      if(type===0x85&&len>=8)sheets.push(u32(p))
      else if(type===0x92&&len>=2){
        for(let j=0;j<Math.min(56,u16(p))&&6+j*4<=len;j++)
          colors[8+j]=[...raw.subarray(p+2+j*4,p+5+j*4)].map(c=>c.toString(16).padStart(2,'0')).join('')
      }else if(type===0x31&&len>=16&&fontList.length<1024){
        if(fontList.length===4)fontList.push(null)
        const n=raw[p+14],wide=raw[p+15]&1,opts=u16(p+2)
        let name=''
        if(16+n*(1+wide)<=len)for(let k=0;k<n;k++)name+=String.fromCharCode(wide?u16(p+16+2*k):raw[p+16+k])
        fontList.push({name,sz:u16(p)/20,bold:u16(p+6)>=600,italic:opts&2,strike:opts&8,underline:raw[p+10],indexed:u16(p+4)})
      }else if(type===0xe0&&len>=20&&xfs.length<4096)xfs.push(p)
    }
    const rgb=i=>colors[i]?'#'+colors[i]:''
    const styles=xfs.map(p=>{
      const font=fontList[u16(p)],opt=raw[p+6],lines=[]
      const a=u32(p+10),b=u32(p+14),fill=u16(p+18)
      const align={
        horizontal:['','left','center','right','','justify','centerContinuous'][opt&7],
        vertical:['top','center','bottom'][(opt>>4)&7],wrapText:opt&8,indent:raw[p+8]&15
      }
      for(let j=0;j<4;j++){
        const k=(a>>>(4*j))&15
        if(strokes[k])lines.push(side(j,k,rgb((j<2?a>>>(16+7*j):b>>>(7*(j-2)))&127)))
      }
      return css(font,align,(b>>>26)===1?rgb(fill&127):'',lines,rgb(font?.indexed))
    })
    const single=new Set([0x201,0x203,0x204,0x205,0x27e,0xfd,0x06,0xd6])
    return name=>{
      const ws=wb.Sheets[name],cells=cellFormats(),start=sheets[wb.SheetNames.indexOf(name)]
      if(start==null||start+8>raw.length||u16(start)!==0x809||u16(start+6)!==0x10)return
      let n=0
      for(let i=start;i+4<=raw.length&&n<300000;){
        const type=u16(i),len=u16(i+2),p=i+4
        i=p+len
        if(type===0x0a||i>raw.length)break
        if(len<6)continue
        const r=u16(p),c=u16(p+2)
        if(c>255)continue
        const add=(x,k)=>{
          if(x<=255&&k<styles.length){cells.add(XLSX.utils.encode_cell({r,c:x}),k);n++}
        }
        if(single.has(type))add(c,u16(p+4))
        else if(type===0xbd||type===0xbe){
          const step=type===0xbd?6:2,last=u16(i-2)
          if(last<=255&&last>=c&&len===6+step*(last-c+1))for(let x=c;x<=last;x++)add(x,u16(p+4+(x-c)*step))
        }
      }
      const out=finish(ws,styles,cells,mdw(fontList[0]))
      if(n>=300000||!styles.length)out.limited=true
      return out
    }
  }

  async function open(bytes,wb){
    let read,previous,cache
    const fallback=name=>({...finish(wb.Sheets[name],[''],cellFormats(),mdw(wb.Styles?.Fonts?.[0])),limited:true})
    try{
      if(bytes[0]===0x50)read=await ooxml(bytes,wb)
      else if(bytes[0]===0xd0)read=biff(bytes,wb)
    }catch{}
    return {async sheet(name){
      if(cache&&name===previous)return cache
      let out
      try{if(read)out=await read(name)}catch{}
      previous=name
      return cache=out||fallback(name)
    }}
  }
  self.SheetStyle={open}
})()
