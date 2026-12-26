// Recurring records keep their original ID for one site. Additional sites have
// independent keys for edits, deletions and completion. Never fan out an existing
// exception or sign-off: that month's previously edited record remains as entered.
export function upgrade(data) {
  data.excel ??= {}
  data.xplan ??= {}
  data.xmatch ??= {}
  if(data.workflow===2)return data
  const original=data.tasks.slice()
  const ids=new Set(original.map(t=>t.id))
  for(const [key,n] of Object.entries(data.progress)){
    const end=key.startsWith('pay:')?6:5
    if(n>=end)data.progress[key]=4
    else if(n>=3)data.progress[key]=3
  }
  for(const t of original) {
    if(!t.n||data.rules[t.id]||t.deleted)continue
    const payroll=t.g===0&&/급여/.test(t.title)&&['1-0','5-1','28-0'].includes(t.id)
    const sites=payroll?[2,1,3]:[t.g,t.also].filter(g=>[1,2,3].includes(g))
    if(sites.length<2)continue
    t.g=sites[0]
    delete t.also
    const suffix=':'+t.id
    const exceptions=new Set([...Object.keys(data.edits),...Object.keys(data.progress).filter(k=>data.progress[k]>0)])
    for(const g of sites.slice(1)){
      const id=t.id+'-site'+g
      if(ids.has(id))continue
      ids.add(id)
      data.tasks.push({...t,g,id})
      for(const key of exceptions)if(key.endsWith(suffix)){
        data.edits[key.slice(0,-suffix.length)+':'+id]={deleted:true}
      }
    }
  }
  data.workflow=2
  data.completedOn={}
  return data
}
