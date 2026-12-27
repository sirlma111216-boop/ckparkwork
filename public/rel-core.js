// Plans are local to a save generation. Never infer a destination from an
// equal amount, a similar filename or the most recent modification time.
;(()=>{
  'use strict'
  const key=(sheet,addr)=>JSON.stringify([sheet,addr])
  const blank=v=>v==null||v===''
  const same=(a,b)=>a===b||blank(a)&&blank(b)
  function delta(source,previous,fields){
    const changes=[],seen=new Set()
    for(const {sheet,addr,derived} of fields){
      const id=key(sheet,addr)
      if(seen.has(id))continue
      seen.add(id)
      const ws=source.wb.Sheets[sheet],c=ws?.[addr],before=previous.Sheets[sheet]?.[addr]?.v??'',raw=c?.v??''
      const i=source.wb.SheetNames.indexOf(sheet)
      if(!ws||i<0||source.wb.Workbook?.Sheets?.[i]?.Hidden||ws['!protect']||c?.f||c?.F||c?.t==='e'||same(before,raw))continue
      changes.push({sheet,addr,before,raw,...(derived?{derived:true}:{})})
    }
    return changes
  }
  function merge(held,changes){
    // Retain the first uncommitted value even if the source is edited again.
    const all=new Map()
    for(const c of [...held,...changes]){
      const id=key(c.sheet,c.addr),prev=all.get(id)
      all.set(id,prev?{...c,before:prev.before}:c)
    }
    return [...all.values()]
  }
  function select(ctx,docs,modules){
    const {source,changes,standardFlow}=ctx
    if(!changes.length)return []
    const possible=modules.flatMap((mod,i)=>{
      if(!mod.routes[source.k])return []
      const ym=mod.period?.(ctx)||ctx.ym
      return [{mod,i,ym}]
    })
    const name=RelIndex.filename(source.name)
    const unique=docs.filter(r=>RelIndex.filename(r.name)===name&&!r.missing).length===1
    const results=[]
    for(const t of docs){
      if(t.id===source.id||t.missing||t.rootName!==source.rootName||t.g!==source.g)continue
      if(standardFlow&&source.k==='ledger'&&['report','monthly'].includes(t.k))continue
      const external=!!name&&t.relations?.links?.includes(name)
      const sameMonth=source.ym===t.ym&&source.ym!=='0000-00'
      const table=source.k!=='transfer'&&t.k!=='transfer'&&sameMonth&&source.g!==0&&source.k!==t.k&&source.relations?.keys?.some(k=>t.relations?.keys?.includes(k))
      const mods=possible.filter(({mod,ym})=>mod.routes[source.k].includes(t.k)&&
        (mod.accept?mod.accept({...source,wb:undefined,ym},t):ym===t.ym)).map(({i,ym})=>({i,ym}))
      if(!external&&!mods.length&&!table)continue
      results.push({id:t.id,mods,table,external:external&&unique,ambiguous:external&&!unique})
    }
    return results
  }
  function plan(ctx,target,link,modules){
    const edits=[],issues=[],notes=[]
    let matched=0,scope=''
    const collect=p=>{
      if(!p)return
      if(p.edits?.length)edits.push(...p.edits)
      if(p.issues)issues.push(...p.issues)
      if(p.notes)notes.push(...p.notes)
      if(p.matched)matched+=Number(p.matched)
      if(p.scope)scope=p.scope
    }
    for(const {i,ym} of link.mods){
      collect(modules[i].plan({...ctx,ym,source:{...ctx.source,ym},target}))
    }
    if(link.table&&!edits.length&&!matched&&!issues.length)collect(RelTables.plan({...ctx,target}))
    if(link.ambiguous)issues.push('외부 참조와 같은 이름의 파일이 여러 개 있습니다.')
    return {edits,issues,notes,matched,scope}
  }
  function protect(target,plan,sourceId,history={}){
    const next=new Map(),records={},issues=[...plan.issues]
    let matched=plan.matched||0,conflict=''
    const {wb,legacy}=target
    for(const e of plan.edits){
      const {sheet,addr,raw}=e
      const tab=wb.SheetNames.indexOf(sheet),ws=wb.Sheets[sheet]
      if(tab<0||!ws||ws['!protect']||wb.Workbook?.Sheets?.[tab]?.Hidden||
        !/^[A-Z]{1,3}[1-9]\d{0,6}$/.test(addr)||!(Number.isFinite(raw)||typeof raw==='string'&&raw.length<=32767)){
        conflict='시트 보호 설정이나 입력 형식을 확인하세요.';break
      }
      const c=ws[addr],p=XLSX.utils.decode_cell(addr),id=key(sheet,addr)
      if(c?.f||c?.F||legacy&&!c||['b','e'].includes(c?.t)||p.c>=16384||p.r>=1048576||
        ws['!rows']?.[p.r]?.hidden||ws['!cols']?.[p.c]?.hidden||
        (ws['!merges']||[]).some(({s,e})=>s.r<=p.r&&p.r<=e.r&&s.c<=p.c&&p.c<=e.c&&(s.r!==p.r||s.c!==p.c))){
        conflict=addr+' · 수식, 숨김 또는 보호된 칸입니다.';break
      }
      if(next.has(id)&&!same(next.get(id).raw,raw)){conflict=addr+' · 여러 값이 한 칸에 연결됩니다.';break}
      next.set(id,{sheet,addr,raw})
      if(same(c?.v,raw)){matched++;continue}
      const prior=history[id]
      if(prior?prior.sourceId!==sourceId||!same(c?.v,prior.raw):
        !blank(c?.v)&&(!Object.hasOwn(e,'expected')||!same(c.v,e.expected))){
        conflict=addr+' · 기존 값이 달라 덮어쓰지 않았습니다.';break
      }
      records[id]={sourceId,raw}
    }
    if(conflict)issues.push(conflict)
    const edits=conflict?[]:[...next].filter(([id])=>records[id]).map(([,v])=>v)
    return {...plan,issues:[...new Set(issues)],edits,matched,records:conflict?{}:records,conflict:!!conflict}
  }
  // Disambiguate after the cell-level comparisons, not before. A folder
  // can contain several different forms of the same document type.
  function choose(plans,prefs={}){
    const buckets=new Map(),selected=[],holds=[]
    for(const p of plans){
      if(!p.hit){if(p.issues.length)holds.push(p);continue}
      if(p.explicit){selected.push(p);continue}
      const slot=JSON.stringify([p.k,p.scope||''])
      if(!buckets.has(slot))buckets.set(slot,[])
      buckets.get(slot).push(p)
    }
    for(const [slot,list] of buckets){
      const pref=prefs[slot],item=pref?list.find(p=>p.id===pref):list.length===1?list[0]:null
      if(item)selected.push(item)
      else holds.push({slot,k:list[0].k,candidates:list.map(p=>p.id),issues:['같은 업무에 해당하는 문서가 여러 개입니다. 연결할 파일을 선택하세요.']})
    }
    return {selected,holds}
  }
  self.RelCore={key,delta,merge,select,plan,protect,choose}
})()
