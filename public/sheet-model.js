// A projection of one worksheet, never a second source of edits. Keep the workbook
// and formula graph inside the worker. A full-column format may reach row 1048576.
;(()=>{
  'use strict'
  const valid=/^[A-Z]{1,3}[1-9]\d{0,6}$/
  const {decode_cell,decode_range}=XLSX.utils
  function format(c,v,old){
    if(v==null||v==='')return ''
    if(c.t==='e')return c.w||'#ERROR!'
    if(typeof v==='boolean')return v?'TRUE':'FALSE'
    if(typeof v!=='number')return String(v)
    const z=c.z||'General'
    try{
      if(/\[\$-F800\]/i.test(z)){
        const d=XLSX.SSF.parse_date_code(v,{date1904:old})
        if(d)return `${d.y}년 ${d.m}월 ${d.d}일 ${'일월화수목금토'[d.q]}요일`
      }
      if(z==='General')return String(Number(v.toPrecision(12)))
      return XLSX.SSF.format(z,v,{date1904:old}).trim()
    }catch{return String(v)}
  }
  function dimensions(ws,style){
    const rows={},cols={},hiddenRows=[],hiddenCols=[]
    const last=decode_range(ws['!ref']||'A1').e
    const limit={r:Math.max(49,last.r),c:Math.max(14,last.c)}
    for(const m of ws['!merges']||[]){
      limit.r=Math.max(limit.r,m.e.r)
      limit.c=Math.max(limit.c,m.e.c)
    }
    for(const i in ws['!rows']){
      const v=ws['!rows'][i]
      if(!v)continue
      if(v.hidden)hiddenRows.push(+i)
      const h=style.heights?.[i]||v.hpx||v.hpt*4/3
      if(h)rows[i]=Math.ceil(h)
    }
    for(const i in ws['!cols']){
      const v=ws['!cols'][i]
      if(!v||+i>limit.c)continue
      if(v.hidden)hiddenCols.push(+i)
      const w=style.widths?.[i]||v.wpx||v.width*7.5
      if(w)cols[i]=Math.round(w)
    }
    return {rows,cols,hiddenRows,hiddenCols,rowCount:Math.min(1048576,limit.r+1),colCount:Math.min(16384,limit.c+1)}
  }
  async function project(current,model,job){
    const {wb,styles}=current
    const preview=job.preview&&wb.SheetNames.includes(job.preview)?job.preview:''
    const sheet=preview||model.sheet,ws=wb.Sheets[sheet],old=model.old
    let style={}
    try{style=await styles.sheet(sheet)}catch{style={limited:true}}
    const marks=new Map(),removed=new Set(!preview&&model.copyTo?model.clearOnCopy:[])
    const edits=preview?[]:job.edits
    for(const e of edits)if(e.sheet===sheet)marks.set(e.addr,e.raw)
    const formula=SheetCalc.create(wb,{edits,old,sheet,copyTo:preview?'':model.copyTo,clearOnCopy:[...removed]})
    const tab=wb.SheetNames.indexOf(sheet)
    const visible=wb.SheetNames.filter((n,i)=>!wb.Workbook?.Sheets?.[i]?.Hidden)
    const paper={...dimensions(ws,style),sheet,preview:!!preview,visible,
      readOnly:!!(preview||style.integrityError||ws['!protect']||current.readOnly||wb.Workbook?.Sheets?.[tab]?.Hidden),
      damaged:!!style.integrityError,
      limited:!!style.limited,legacy:!!current.legacy,styles:style.styles||[],approvals:style.approvals||[],
      merges:ws['!merges']||[],cells:{},name:preview||model.copyTo||sheet}
    if(preview){
      const day=ws[current.code==='report'?'E5':'D3']?.v
      const month=sheet.match(/^(\d{4})[.-](\d\d?)$/)
      if(current.code==='ledger'&&month&&/잔액/.test(ws.G6?.v||'')){
        paper.day=month[1]+'-'+month[2].padStart(2,'0')+'-01'
      }else if(typeof day==='number'&&day>0&&day<2958466){
        paper.day=new Date((Math.floor(day)+(old?1462:0)-25569)*86400000).toISOString().slice(0,10)
      }else if(typeof day==='string'&&/^\d{4}-\d{2}-\d{2}$/.test(day))paper.day=day
    }
    const keys=Object.keys(ws).filter(a=>valid.test(a)&&ws[a]&&(ws[a].t!=='z'||ws[a].c||ws[a].F||ws[a].f))
    for(const a of marks.keys())if(!ws[a]||ws[a].t==='z')keys.push(a)
    for(const a of keys){
      const {r,c}=decode_cell(a)
      if(r<1048576&&c<16384){
        paper.rowCount=Math.max(r+1,paper.rowCount)
        paper.colCount=Math.max(c+1,paper.colCount)
      }
    }
    const part=(a)=>{
      const c=ws[a]||{},f=!removed.has(a)&&(c.f||c.F)
      const cell={v:c.v??'',t:c.t}
      if(c.c?.length)cell.note=c.c.map(v=>v.t).filter(Boolean).join('\n').slice(0,5000)
      let v=marks.has(a)?marks.get(a):removed.has(a)?'':cell.v
      if(marks.has(a))cell.raw=v
      if(f){
        cell.f=c.f||'배열 수식'
        const cached=!preview&&model.formulaCache?.[a]
        if(!preview&&edits.length&&Number.isFinite(cached))v=cached
        else{
          const result=formula(sheet,a)
          v=result.value
          if(result.stale)cell.stale=true
        }
      }
      cell.w=format(c,v,old)
      if(c.z&&XLSX.SSF.is_date(c.z)&&!/[hHsS]/.test(c.z.replace(/"[^"]*"/g,'')))cell.date=true
      if(c.t==='b'||c.t==='e'||c.F&&!removed.has(a))cell.lock=true
      if((c.t==='z'||!c.t)&&c.z&&/[#0]/.test(c.z)&&!cell.date)cell.numeric=true
      return cell
    }
    // The bridge supplies additional tiles for unusually large data sheets.
    // Only the projected worksheet is cached, and only until the next request.
    const indexed=!!style.styleBlocks||keys.length>24000||Object.keys(style.cells||{}).length>60000
    const bucket=(r,c)=>Math.floor(r/180)+':'+Math.floor(c/40)
    const blocks=new Map()
    const index=a=>{
      const {r,c}=decode_cell(a),id=bucket(r,c)
      if(!blocks.has(id))blocks.set(id,[])
      blocks.get(id).push(a)
    }
    const css=style.cells||{}
    if(indexed){
      for(const a of new Set([...keys,...Object.keys(css)]))if(valid.test(a))index(a)
      paper.blocks=[...new Set([...blocks.keys(),...(style.styleBlocks||[])])]
      paper.css={}
    }else{
      for(const a of keys)paper.cells[a]=part(a)
      paper.css=css
    }
    current.tile=id=>{
      const cells={},formats=style.styleTile?.(id)||{}
      for(const a of blocks.get(id)||[]){
        if(ws[a]?.t!=='z'||marks.has(a)||ws[a]?.c||ws[a]?.F||ws[a]?.f)cells[a]=part(a)
        if(css[a]!=null)formats[a]=css[a]
      }
      return {cells,formats}
    }
    current.find=(needle,skip='')=>{
      const q=needle.toLocaleLowerCase().trim()
      let first='',next=false
      for(const a of keys){
        const value=marks.has(a)?marks.get(a):removed.has(a)?'':ws[a]?.v
        if(String(value??'').toLocaleLowerCase().includes(q)||String(ws[a]?.w||'').toLocaleLowerCase().includes(q)){
          if(!first)first=a
          if(next||!skip)return a
        }
        if(skip===a)next=true
      }
      return first
    }
    return paper
  }
  self.SheetModel={project}
})()
