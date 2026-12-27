// Resolve rows against the selected sheet plus this edit generation. A new
// day's template supplies categories and cells, never yesterday's row mask.
;(()=>{
  'use strict'
  const filled=v=>v!=null&&String(v).trim()!==''
  const init=new Set(['이전 자료 비움','잔액 이월','항목 유지','작성일'])
  const position=a=>Number(a.match(/\d+$/)?.[0])
  function clock(value){
    if(!Number.isFinite(value)||value<0||value>=1)return value
    const sec=Math.round(value*86400)%86400
    return [Math.floor(sec/3600),Math.floor(sec/60)%60,...(sec%60?[sec%60]:[])].map(n=>String(n).padStart(2,'0')).join(':')
  }
  function iso(v,old){
    const day=String(v).match(/^([1-9]|[12]\d|3[01])(?:\([가-힣·]{1,12}\))?$/)
    if(day)return day[1].padStart(2,'0')+'일'
    if(typeof v==='number'&&v>=1&&v<2957000)return new Date((Math.floor(v)+(old?1462:0)-25569)*86400000).toISOString().slice(0,10)
    const d=String(v||'').trim().match(/^(\d{4})[년./-]\s*(\d\d?)[월./-]\s*(\d\d?)(?:\D|$)/)
    return d?d[1]+'-'+d[2].padStart(2,'0')+'-'+d[3].padStart(2,'0'):''
  }
  // A manual choice always wins. Only take an unambiguous date tab.
  function periodSheet(wb,day){
    const [y,m,d]=day.split('-').map(Number),byDay=[],byMonth=[]
    for(const [i,name] of wb.SheetNames.entries()){
      if(wb.Workbook?.Sheets?.[i]?.Hidden)continue
      const t=name.trim().replace(/\s+/g,'')
      const date=t.match(/^(?:(\d{4})[.년-])?(\d\d?)[.월-](\d\d?)일?$/)
      const month=t.match(/^(?:(\d{4})[.년-])?(\d\d?)월$/)||t.match(/^(\d{4})[.-](\d\d?)$/)
      if(date&&(!date[1]||+date[1]===y)&&+date[2]===m&&+date[3]===d)byDay.push(name)
      if(month&&(!month[1]||+month[1]===y)&&+month[2]===m)byMonth.push(name)
    }
    return (byDay.length===1?byDay[0]:!byDay.length&&byMonth.length===1?byMonth[0]:'')
  }
  // A user-defined key column is a navigator, never a deletion rule.
  function custom(ws,ranges=[],legacy=false){
    const groups=[]
    for(const item of ranges.slice(0,20)){
      const m=/^([A-Z]{1,3})([1-9]\d{0,6}):\1([1-9]\d{0,6})$/.exec(item.range)
      if(!m||+m[3]-m[2]>=10000||+m[3]>(legacy?65536:1048576))continue
      const col=m[1],c=XLSX.utils.decode_col(col)
      if(c>=(legacy?256:16384))continue
      const rows=[],skip=new Set()
      for(const merge of ws['!merges']||[]){
        if(c<merge.s.c||c>merge.e.c)continue
        for(let r=Math.max(+m[2],merge.s.r+1);r<=Math.min(+m[3],merge.e.r+1);r++)
          if(c!==merge.s.c||r!==merge.s.r+1)skip.add(r)
      }
      for(let r=+m[2];r<=+m[3];r++){
        const cell=ws[col+r]
        if(!skip.has(r)&&!cell?.f&&!cell?.F&&cell?.t!=='e'&&cell?.t!=='b'&&(!legacy||cell))rows.push(r)
      }
      if(rows.length)groups.push({title:item.title,role:'custom',inputs:[col],keys:[col],focus:col,rows,inferred:true})
    }
    return groups
  }
  function prepare(wb,model,edits,groups=[],legacy=false){
    const {sheet,copyTo,paper}=model,ws=wb.Sheets[sheet]
    const amount=v=>typeof v==='number'?v.toLocaleString('ko-KR',{maximumFractionDigits:8}):String(v)
    const removed=new Set(copyTo?model.clearOnCopy:[])
    const values=new Map(),typed=new Set(),cleared=new Set(),show=new Map(),hide=new Set()
    const reveal=(name,r)=>{
      if(!wb.Sheets[name]?.['!rows']?.[r-1]?.hidden)return
      if(!show.has(name))show.set(name,new Set())
      show.get(name).add(r)
    }
    for(const e of edits){
      const name=e.sheet||sheet,r=position(e.addr),manual=!init.has(e.source)
      if(manual&&filled(e.raw))reveal(name,r)
      if(name!==sheet)continue
      values.set(e.addr,e.raw)
      if(manual)(filled(e.raw)?typed:cleared).add(e.addr)
    }
    const value=a=>values.has(a)?values.get(a):removed.has(a)?'':ws[a]?.v
    const locked=a=>!!(ws[a]?.F||ws[a]?.f&&!removed.has(a)||['e','b'].includes(ws[a]?.t))
    const keep=new Set()
    // Keep the top cells of vertically merged labels (e.g. 휴가 and 입사자).
    for(const m of ws['!merges']||[])if(m.s.r!==m.e.r)keep.add(m.s.r+1)
    const list=[],occupied=new Set(),collapsed=new Set()
    for(const group of groups){
      const {rows,keys,inputs,role,title,focus,inferred}=group
      if(role==='outline'){
        if(paper){
          const items=group.points.map(a=>{
            const r=position(a),col=a.slice(0,-String(r).length)
            const label=String(ws[a]?.f?ws[a]?.w||value(a)||'계산 결과':value(a)??'').trim().slice(0,100)
            return {r,col,label,complete:true}
          })
          list.push({title,role,inputs,keys,items,count:items.length,inferred:true,readOnly:true,method:group.method})
        }
        continue
      }
      if(role==='checklist'){
        if(paper){
          const items=group.pairs.map(({addr,title,date})=>({
            r:+addr.slice(1),label:title,day:date,col:addr[0],complete:value(addr)==='☑',partial:false,blank:false
          }))
          list.push({title,role,inputs,keys,items,count:items.filter(x=>x.complete).length,inferred:true})
        }
        continue
      }
      const items=[]
      let count=0
      const dateCol=group.dateColumn||(keys[0]==='S'&&inputs.includes('C')?'C':'')
      for(const r of rows){
        const complete=keys.some(c=>filled(value(c+r)))
        const partial=inputs.some(c=>typed.has(c+r))
        const erased=inputs.some(c=>cleared.has(c+r))
        const active=complete||partial
        if(complete)count++
        if(!inferred){
          if(active){
            occupied.add(r)
            reveal(sheet,r)
          }else if(!keep.has(r)&&(copyTo||erased&&!inputs.some(c=>filled(value(c+r))))){
            collapsed.add(r)
            if(!legacy&&!ws['!rows']?.[r-1]?.hidden)hide.add(r)
          }
        }
        if(!paper)continue
        const candidates=group.readOnly?inputs:inputs.filter(c=>!locked(c+r)&&(!inferred||!legacy||ws[c+r]))
        if(!candidates.length||!group.readOnly&&!active&&keys.every(c=>!candidates.includes(c))){
          if(complete)count--
          continue
        }
        const used=inputs.filter(c=>filled(value(c+r)))
        const labels=(group.labelColumns||[]).filter(c=>filled(value(c+r))&&!ws['!cols']?.[XLSX.utils.decode_col(c)]?.hidden)
        const label=[...new Set([...labels,...used.filter(c=>!keys.includes(c)),...used.filter(c=>keys.includes(c))])]
          .map(c=>amount(group.timeColumns?.includes(c)?clock(value(c+r)):value(c+r)).trim().slice(0,42)).slice(0,4).join(' · ')
        if(group.timeColumns)for(const c of group.timeColumns)(paper.clocks||=[]).push(c+r)
        const day=dateCol?iso(value(dateCol+(r+(group.dateOffset||0))),model.old):''
        const col=candidates.includes(focus)?focus:candidates[0]
        const jump=!active&&filled(value(col+r))?candidates.find(c=>keys.includes(c)&&!filled(value(c+r)))||col:col
        items.push({r,label:label.slice(0,110),day,col:jump,complete,partial:partial&&!complete,blank:!used.length&&!labels.length&&!group.readOnly})
      }
      if(items.length)list.push({title,role,inputs,keys,items,count,inferred:!!inferred,readOnly:!!group.readOnly,method:group.method})
    }
    // A statement may end at the column headings with a footer or a
    // drawing. BIFF cannot write to cells for which no record exists.
    // If all inferred targets were absent, index the actual content.
    if(paper&&legacy&&!list.length&&groups.length&&groups.every(g=>g.inferred&&!g.readOnly)){
      const outline=self.FormPatterns?.reference(ws)
      if(outline?.length)return prepare(wb,model,edits,outline,legacy)
    }
    for(const r of occupied){collapsed.delete(r);hide.delete(r)}
    for(const r of show.get(sheet)||[]){collapsed.delete(r);hide.delete(r)}
    if(paper){
      const hidden=new Set(paper.hiddenRows)
      for(const r of collapsed)hidden.add(r-1)
      for(const r of show.get(sheet)||[])hidden.delete(r-1)
      paper.hiddenRows=[...hidden].sort((a,b)=>a-b)
      paper.groups=list
    }
    model.rowVisibility=[]
    if(hide.size&&!show.has(sheet))show.set(sheet,new Set())
    for(const [name,rows] of show)
      model.rowVisibility.push({sheet:name,show:[...rows],hide:name===sheet?[...hide]:[]})
  }
  // Update numeric results supported by the same evaluator as the viewport.
  // Leave unsupported, textual, error and unrelated caches to Excel.
  function totals(wb,model,edits,kind){
    if(!edits.length)return []
    const calc=SheetCalc.create(wb,{...model,edits}),plans=[]
    const edited=new Set(edits.map(e=>e.sheet||model.sheet))
    // Fee documents print invoices from another tab. Re-evaluate the two
    // generations independently (an empty address forces a fresh baseline).
    // An unrelated formula with an old cache is not an edit dependency.
    const fees=kind==='feeTotal'||kind==='feeDetail'
    const prior=fees&&SheetCalc.create(wb,{sheet:model.sheet,edits:[{addr:'',raw:0}]})
    const sheets=fees?new Set([...edited,...wb.SheetNames]):edited
    let remaining=40000
    for(const sheet of sheets){
      const ws=wb.Sheets[sheet],values={}
      if(fees&&(!ws||ws['!protect']||wb.Workbook?.Sheets?.[wb.SheetNames.indexOf(sheet)]?.Hidden))continue
      let budget=10000
      for(const a of Object.keys(ws)){
        if(!ws[a]?.f||ws[a].F||!/^([A-Z]{1,3})\d+$/.test(a))continue
        if(--budget<0)break
        if(fees&&(--remaining<0||ws[a].t!=='n'||/[\[\]#]/.test(ws[a].f)))continue
        const result=calc(sheet,a)
        if(result.stale||!Number.isFinite(result.value)||ws[a].v===result.value)continue
        if(fees){
          const old=prior(sheet,a)
          if(old.stale||!Number.isFinite(old.value)||old.value===result.value)continue
        }
        values[a]=result.value
      }
      // FormExport only updates a tab without direct edits when explicitly
      // marked as a dependent output. No formula text is replaced.
      if(Object.keys(values).length)plans.push({sheet,values,...(!edited.has(sheet)?{external:true}:{})})
      if(fees&&remaining<=0)break
    }
    return plans
  }
  self.SheetItems={prepare,totals,custom,periodSheet}
})()
