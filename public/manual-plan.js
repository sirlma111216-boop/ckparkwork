;(()=>{
  'use strict'
  const clean=s=>typeof s==='string'?s.normalize('NFKC').replace(/\s+/g,''):''
  const day=s=>typeof s==='string'&&/^\d{4}-\d\d-\d\d$/.test(s)&&
    Number.isFinite(Date.parse(s))&&new Date(s).toISOString().slice(0,10)===s
  const idOf=(kind,raw,date,title)=>JSON.stringify([kind,raw,date,clean(title)])
  const count=(map,k)=>map.set(k,(map.get(k)||0)+1)
  function append(map,k,value){
    if(!map.has(k))map.set(k,[])
    map.get(k).push(value)
  }
  // The migration keeps one original task ID and appends -siteN to its siblings.
  // Matching words alone never authorize completing unrelated tasks together.
  function family(cards){
    if(cards.length===1)return true
    if(!cards.length||typeof cards[0].id!=='string')return false
    const stem=cards[0].id.replace(/-site[123]$/,'')
    return !!stem&&new Set(cards.map(c=>c.id)).size===cards.length&&
      new Set(cards.map(c=>c.g)).size===cards.length&&cards.every(c=>
        [1,2,3].includes(c.g)&&(c.id===stem||c.id===stem+'-site'+c.g))
  }
  // A title can contain punctuation of its own. Accept separators only between
  // complete consecutive annual titles, never by matching a substring.
  function annualCards(months,title){
    const found=[]
    for(const parts of months||[]){
      for(let i=0;i<parts.length;i++){
        let offset=0
        for(let j=i;j<parts.length;j++){
          const name=clean(parts[j].title)
          if(!name||!title.startsWith(name,offset))break
          offset+=name.length
          if(offset===title.length){
            found.push(parts.slice(i,j+1))
            break
          }
          if(!['·','/'].includes(title[offset]))break
          offset++
        }
      }
    }
    return found.length===1?found[0]:[]
  }
  function plan({rows=[],tasks=[],annual=[],baseline,resolve}){
    const next={...baseline},writes=[],updates=[],conflicts=[]
    let skipped=0,matched=0,partial=0
    const byTask=new Map(),byMonth=new Map(),keys=new Map()
    for(const t of tasks){
      count(keys,t.key)
      append(byTask,idOf('task',t.raw,t.d,t.title),t)
    }
    for(const m of annual){
      for(const p of m.parts)count(keys,p.key)
      append(byMonth,m.raw,m.parts)
    }
    // Count all claims first. This way a duplicate blocks both rows independent
    // of order, including an annual entry claimed by two overlapping groups.
    const ids=new Map(),cells=new Map(),claims=new Map()
    const entries=rows.map(row=>{
      const {kind,raw,date,title,sheet,addr}=row
      const id=idOf(kind,raw,date,title),cell=JSON.stringify([sheet,String(addr).toUpperCase()])
      count(ids,id)
      count(cells,cell)
      let cards=[]
      if(kind==='task'){
        const candidates=byTask.get(id)||[]
        if(family(candidates))cards=candidates
      }else if(kind==='annual'&&raw===date&&typeof raw==='string'&&raw.endsWith('-01')){
        cards=annualCards(byMonth.get(raw),clean(title))
      }
      const targets=cards.map(c=>{
        count(claims,c.key)
        return {key:c.key,p:c.p,max:kind==='annual'?1:c.steps?.length}
      }).sort((a,b)=>a.key<b.key?-1:a.key>b.key?1:0)
      return {row,id,cell,targets}
    })
    for(const {row,id,cell,targets} of entries){
      const {sheet,addr,raw,date,title,checked,mark}=row
      const prev=baseline?.[id]
      if(!clean(sheet)||!/^[A-Z]{1,3}[1-9]\d{0,6}$/.test(addr)||!clean(title)||!day(raw)||!day(date)||
        typeof checked!=='boolean'||mark!=null&&!['☑','□'].includes(mark)||
        cells.get(cell)!==1||ids.get(id)!==1||!targets.length||targets.some(c=>
          !clean(c.key)||keys.get(c.key)!==1||claims.get(c.key)!==1||!Number.isInteger(c.max)||c.max<1||
          !Number.isInteger(c.p)||c.p<0||c.p>c.max)||
        prev&&(prev.cards?.length!==targets.length||targets.some((c,i)=>
          c.key!==prev.cards[i].key||c.max!==prev.cards[i].max))){
        skipped++
        continue
      }
      matched++
      const done=targets.filter(c=>c.p===c.max).length,total=targets.length
      const complete=done===total
      const excelChanged=prev&&prev.checked!==checked
      const appChanged=prev&&targets.some((c,i)=>prev.cards[i].p!==c.p)
      // Only a transition from a previously synced check to an empty box
      // expresses an Excel undo. A blank box cannot encode partial progress.
      let useExcel=prev?excelChanged:checked
      if(excelChanged&&appChanged&&checked!==complete){
        const choice=typeof resolve==='string'?resolve:resolve?.[id]
        if(choice!=='app'&&choice!=='excel'){
          conflicts.push({id,sheet,addr,raw,date,title,checked,done,total,
            p:targets.reduce((n,c)=>n+c.p,0),max:targets.reduce((n,c)=>n+c.max,0)})
          continue
        }
        useExcel=choice==='excel'
      }
      const final=useExcel?checked:complete
      if(checked!==final)writes.push({sheet,addr,raw:final?'☑':'□'})
      for(const [i,c] of targets.entries()){
        const old=prev?.cards[i]
        // Only an Excel completion can remember a stage for a later undo.
        // Never infer past approvals when an app-completed card is unchecked.
        if(final&&c.p<c.max){
          if(c.p)c.restore=c.p
          c.p=c.max
          updates.push({key:c.key,p:c.p})
        }else if(final&&old?.restore){
          c.restore=old.restore
        }else if(!final&&useExcel&&c.p===c.max){
          c.p=Number.isInteger(old?.restore)&&old.restore>0&&old.restore<c.max?old.restore:0
          updates.push({key:c.key,p:c.p})
        }
      }
      if(!final&&targets.some(c=>c.p>0))partial++
      next[id]={checked:final,cards:targets}
    }
    return {next,writes,updates,conflicts,skipped,matched,partial}
  }
  self.ManualPlan={plan}
})()
