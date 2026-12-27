// Read referenced addresses from a local, uniquely named source only.
// Formulas stay in the destination. Only a numeric cached result may change.
;(()=>{
  'use strict'
  function project({source,changes},target,edits){
    const links=target.relations?.links
    const sourceName=RelIndex.filename(source.name)
    if(!links?.includes(sourceName))return {caches:[],issues:[]}
    const ids=links.flatMap((s,i)=>s===sourceName?[i+1]:[])
    const next=SheetCalc.create(source.wb,{edits:changes})
    const prev=SheetCalc.create(source.wb,{edits:changes.map(e=>({...e,raw:e.before}))})
    const issues=new Set(),caches=[]
    const ext=/(?:'[^']*?\[(\d+)\]((?:[^']|'')+)'|\[(\d+)\]([\p{L}\d_.]+))!\$?([A-Z]{1,3})\$?([1-9]\d{0,6})(?![\d:])/gu
    for(const [i,sheet] of target.wb.SheetNames.entries()){
      const ws=target.wb.Sheets[sheet],values={}
      if(target.wb.Workbook?.Sheets?.[i]?.Hidden||ws['!protect'])continue
      const oldWs={...ws},newWs={...ws},check=[]
      for(const a in ws){
        const cell=ws[a],f=cell?.f
        if(!f||cell.F||!f.includes('[')||f.includes('"')||f.length>2048)continue
        let affected=false,unsafe=false
        const replace=which=>f.replace(ext,(match,id1,n1,id2,n2,c,r)=>{
          if(!ids.includes(+(id1||id2)))return match
          const tab=(n1||n2).replaceAll("''","'"),addr=c+r
          const k=source.wb.SheetNames.indexOf(tab)
          if(k<0||source.wb.Workbook?.Sheets?.[k]?.Hidden){unsafe=true;return match}
          const now=next(tab,addr),before=prev(tab,addr)
          if(now.stale||before.stale){unsafe=true;return match}
          if(now.value!==before.value)affected=true
          const val=which?now.value:before.value
          if(val!=null&&val!==''&&!Number.isFinite(val)){unsafe=true;return match}
          return '('+(val||0)+')'
        })
        const after=replace(true),before=replace(false)
        if(!affected)continue
        if(unsafe||after.includes('[')||target.legacy){
          issues.add('외부 참조 중 Excel에서 다시 계산할 수식이 있습니다.');continue
        }
        oldWs[a]={...cell,f:before}
        newWs[a]={...cell,f:after}
        check.push(a)
      }
      if(!check.length)continue
      const calc=(s,updates)=>SheetCalc.create({...target.wb,Sheets:{...target.wb.Sheets,[sheet]:s}},
        {sheet,edits:[{sheet:'',addr:'',raw:0},...updates]})
      const a=calc(oldWs,[]),b=calc(newWs,edits)
      for(const addr of check){
        const from=a(sheet,addr),to=b(sheet,addr)
        if(from.stale||to.stale||!Number.isFinite(to.value)){issues.add('복합 수식은 Excel에서 다시 계산해야 합니다.');continue}
        if(to.value!==from.value&&ws[addr].v!==to.value)values[addr]=to.value
      }
      if(Object.keys(values).length)caches.push({sheet,values})
    }
    return {caches,issues:[...issues]}
  }
  self.RelFormulas={project}
})()
