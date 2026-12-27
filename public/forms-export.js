// This is the browser template writer. It edits explicit input coordinates only.
// Never convert a whole workbook to a table or serialize private data into the workspace.
const FormExport=(()=>{
  const xmlNS='http://www.w3.org/XML/1998/namespace'
  const tag=(p,n)=>Array.from(p.getElementsByTagNameNS('*',n))
  const one=(p,n)=>tag(p,n)[0]
  const get=(p,n)=>p.getAttribute(n)||''
  function element(p,name,attrs={}){
    const el=p.ownerDocument.createElementNS(p.namespaceURI,name)
    for(const [key,val] of Object.entries(attrs))el.setAttribute(key,String(val))
    return el
  }
  function parse(text){
    if(/<!DOCTYPE/i.test(text))throw Error('지원하지 않는 XML 선언입니다.')
    const d=new DOMParser().parseFromString(text,'application/xml')
    if(one(d,'parsererror'))throw Error('양식 XML을 읽을 수 없습니다.')
    return d
  }
  const xml=doc=>'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'+new XMLSerializer().serializeToString(doc.documentElement)
  const dir=name=>name.slice(0,name.lastIndexOf('/')+1)
  const relPath=path=>dir(path)+'_rels/'+path.slice(dir(path).length)+'.rels'
  function part(base,relative){
    const u=new URL(relative,'https://package.invalid/'+base)
    if(u.origin!=='https://package.invalid')throw Error('외부 참조는 복사할 수 없습니다.')
    return decodeURIComponent(u.pathname.slice(1))
  }
  const colNum=addr=>[...addr.replace(/\d+$/,'')].reduce((a,s)=>26*a+s.charCodeAt(0)-64,0)
  const number=addr=>Number(addr.match(/\d+$/)?.[0])
  const coord=addr=>/^[A-Z]{1,3}[1-9]\d{0,6}$/.test(addr)&&colNum(addr)<=16384&&number(addr)<=1048576
  function cellNode(sheet,addr){
    if(!coord(addr))throw Error('유효하지 않은 셀 위치입니다.')
    const table=one(sheet,'sheetData'),r=number(addr),col=colNum(addr)
    const rows=Array.from(table.children)
    let row=rows.find(x=>+get(x,'r')===r)
    if(!row){
      row=element(table,'row',{r})
      table.insertBefore(row,rows.find(x=>+get(x,'r')>r)||null)
    }
    const cells=Array.from(row.children)
    let c=cells.find(x=>get(x,'r')===addr)
    if(!c){
      c=element(row,'c',{r:addr})
      row.insertBefore(c,cells.find(x=>x.localName!=='c'||colNum(get(x,'r'))>col)||null)
      row.removeAttribute('spans')
    }
    if(one(c,'f'))throw Error('수식 셀 '+addr+'은 직접 수정할 수 없습니다.')
    return c
  }
  function setValue(sheet,{addr,raw}){
    const c=cellNode(sheet,addr)
    for(const x of Array.from(c.children))if(['v','is'].includes(x.localName))x.remove()
    c.removeAttribute('t')
    if(raw===null||raw==='')return
    let child
    if(typeof raw==='number'&&Number.isFinite(raw)){
      child=element(c,'v');child.textContent=String(raw)
    }else{
      if(typeof raw!=='string'||raw.length>32767||/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/.test(raw))throw Error('입력 내용을 확인하세요. '+addr)
      // Explicit text prevents a leading =, -, + or @ from turning into a formula.
      c.setAttribute('t','inlineStr')
      child=element(c,'is')
      const t=element(c,'t');t.setAttributeNS(xmlNS,'xml:space','preserve')
      t.textContent=raw.replace(/_x([0-9a-f]{4})_/gi,'_x005F_x$1_')
      child.appendChild(t)
    }
    c.insertBefore(child,c.firstChild)
  }
  function editable(doc){
    const protection=one(doc,'sheetProtection')
    if(protection&&!['false','0'].includes(get(protection,'sheet')))throw Error('보호된 시트는 변경하지 않습니다. 편집 가능한 양식을 선택하세요.')
  }
  function setRowVisibility(doc,plan){
    // Only the form model can distinguish transaction slots from headings or totals.
    // Keep heights, styles, outlines and all cells on both hidden and visible rows.
    const table=one(doc,'sheetData')
    const rows=Array.from(table.children)
    let i=0
    for(const r of [...plan.keys()].sort((a,b)=>a-b)){
      while(i<rows.length&&+get(rows[i],'r')<r)i++
      let row=rows[i]
      if(!row||+get(row,'r')!==r){
        if(!plan.get(r))continue
        row=element(table,'row',{r})
        table.insertBefore(row,rows[i]||null)
      }
      if(plan.get(r))row.setAttribute('hidden','1')
      else row.removeAttribute('hidden')
    }
  }
  function resetTransactions(doc,addresses){
    // Only invoked for the newly cloned worksheet. All cell styles stay put.
    editable(doc)
    const clear=new Set(addresses)
    for(const c of tag(doc,'c')){
      if(!clear.has(get(c,'r')))continue
      const f=one(c,'f')
      if(f&&(get(f,'t')&&!['normal'].includes(get(f,'t'))||!/^[\d()+\-*/., ]+$/.test(f.textContent)))
        throw Error('수식 보호를 위해 새 시트의 이전 거래를 비울 수 없습니다. '+get(c,'r'))
      for(const x of Array.from(c.children))if(['v','is','f'].includes(x.localName))x.remove()
      c.removeAttribute('t')
    }
  }
  function cacheTotals(doc,cache){
    // Keep formulas untouched. The following day's report can consume the new
    // cached results even if the user has never launched desktop Excel.
    for(const c of tag(doc,'c')){
      const v=cache[get(c,'r')]
      if(!Number.isFinite(v))continue
      const formula=one(c,'f')
      if(!formula||get(formula,'t')==='array')continue
      let child=one(c,'v')
      if(!child){
        child=element(c,'v')
        c.insertBefore(child,formula.nextSibling)
      }
      c.removeAttribute('t')
      child.textContent=String(v)
    }
  }
  function nextPath(pkg,path){
    const [,base,ext]=path.match(/^(.*?)(?:\d+)?(\.[^./]+)$/)
    let i=1
    while(pkg.entries.has(base+i+ext))i++
    return base+i+ext
  }
  function typeCopy(types,from,to){
    const orig=tag(types,'Override').find(x=>get(x,'PartName')==='/'+from)
    if(!orig)return
    const item=orig.cloneNode(true);item.setAttribute('PartName','/'+to)
    types.documentElement.appendChild(item)
  }
  async function duplicateRelated(pkg,types,source,dest){
    const path=relPath(source)
    if(!pkg.entries.has(path))return
    const doc=parse(await pkg.text(path))
    for(const link of tag(doc,'Relationship')){
      if(get(link,'TargetMode')==='External')continue
      const from=part(source,get(link,'Target'))
      const what=get(link,'Type').split('/').pop()
      if(what==='image')continue
      if(!['drawing','vmlDrawing','comments','printerSettings'].includes(what)||!pkg.entries.has(from))
        throw Error('복제할 시트에 표·차트 등 별도 개체가 있습니다. Excel에서 날짜 시트를 복사한 뒤 다시 등록하세요.')
      const to=nextPath(pkg,from)
      typeCopy(types,from,to)
      pkg.entries.set(to,pkg.entries.get(from))
      link.setAttribute('Target','/'+to)
      if(pkg.entries.has(relPath(from)))await duplicateRelated(pkg,types,from,to)
    }
    await pkg.write(relPath(dest),xml(doc))
  }
  async function copySheet(pkg,book,rels,types,sheetList,src,dst){
    const original=sheetList.find(t=>t.name===src)
    if(!original||!dst||dst.length>31||/[:\\/?*\[\]]/.test(dst)||sheetList.some(t=>t.name.toLowerCase()===dst.toLowerCase()))throw Error('복제하려는 시트 이름을 확인하세요.')
    if(['1','true'].includes(one(book,'workbookProtection')?.getAttribute('lockStructure')))throw Error('통합 문서 구조가 보호되어 있습니다.')
    const dest=nextPath(pkg,original.path)
    const ids=tag(rels,'Relationship').map(n=>get(n,'Id'))
    let i=1
    while(ids.includes('rId'+i))i++
    const rid='rId'+i
    const rel=original.rel.cloneNode(true)
    rel.setAttribute('Id',rid);rel.setAttribute('Target','/'+dest)
    rels.documentElement.appendChild(rel)
    typeCopy(types,original.path,dest)
    await duplicateRelated(pkg,types,original.path,dest)
    const node=original.node.cloneNode(true)
    node.setAttribute('name',dst)
    node.setAttribute('sheetId',1+Math.max(...sheetList.map(t=>+get(t.node,'sheetId'))))
    Array.from(node.attributes).find(x=>x.localName==='id').value=rid
    node.removeAttribute('state')
    original.node.parentNode.appendChild(node)
    const oldIndex=sheetList.indexOf(original),newIndex=sheetList.length
    for(const n of tag(book,'definedName')){
      if(get(n,'localSheetId')!==String(oldIndex))continue
      const duplicate=n.cloneNode(true)
      duplicate.setAttribute('localSheetId',newIndex)
      const quote=s=>"'"+s.replaceAll("'","''")+"'!"
      duplicate.textContent=n.textContent.replaceAll(quote(src),quote(dst)).replaceAll(src+'!',quote(dst))
      n.parentNode.appendChild(duplicate)
    }
    // Excel refreshes application metadata on its next save.
    if(pkg.entries.has('docProps/app.xml')){
      const app=parse(await pkg.text('docProps/app.xml'))
      const vec=one(app,'TitlesOfParts')&&one(one(app,'TitlesOfParts'),'vector')
      const counts=tag(one(app,'HeadingPairs')||app,'i4')
      if(vec&&counts.length&&Number(counts[0].textContent)===newIndex&&vec.children.length>=newIndex){
        const title=vec.firstElementChild.cloneNode(true);title.textContent=dst
        vec.insertBefore(title,vec.children[newIndex]||null)
        vec.setAttribute('size',vec.children.length);counts[0].textContent=newIndex+1
        await pkg.write('docProps/app.xml',xml(app))
      }
    }
    const doc=parse(await pkg.text(original.path))
    for(const attr of Array.from(doc.documentElement.attributes))if(attr.localName==='uid')attr.value='{'+crypto.randomUUID().toUpperCase()+'}'
    pkg.entries.set(dest,pkg.entries.get(original.path))
    sheetList.push({name:dst,node,path:dest,rel})
    return doc
  }
  async function create(file,{edits=[],sheet,copyTo,formulaCache,formulaCaches=[],clearOnCopy,rowVisibility=[]}){
    if(/\.xls$/i.test(file.name))return new Promise((resolve,reject)=>{
      const worker=new Worker('forms-xls.js')
      const timer=setTimeout(()=>finish(),60000)
      function finish(result){
        worker.terminate();clearTimeout(timer)
        if(result?.blob)resolve(result.blob)
        else reject(Error(result?.error||'XLS 작성에 실패했습니다. XLSX로 저장한 사본을 선택하세요.'))
      }
      worker.onmessage=e=>finish(e.data)
      worker.onerror=()=>finish()
      worker.postMessage({file,edits,copyTo,rowVisibility})
    })
    if(!/\.(xlsx|xlsm)$/i.test(file.name))throw Error('작성 양식은 XLSX 또는 XLSM 파일이 필요합니다.')
    const pkg=OfficePackage.open(new Uint8Array(await file.arrayBuffer()))
    if([...pkg.entries.keys()].some(k=>k.startsWith('_xmlsignatures/')))throw Error('서명된 문서는 변경할 수 없습니다. 서명 전 양식을 선택하세요.')
    const wb='xl/workbook.xml',relsPath=relPath(wb)
    const [book,rels,types]=await Promise.all([wb,relsPath,'[Content_Types].xml'].map(async path=>parse(await pkg.text(path))))
    const list=tag(book,'sheet').map(node=>{
      const id=Array.from(node.attributes).find(x=>x.localName==='id')?.value
      const rel=tag(rels,'Relationship').find(n=>get(n,'Id')===id)
      return {node,name:get(node,'name'),rel,path:part(wb,get(rel,'Target'))}
    })
    const changed=new Map()
    if(copyTo){
      if(clearOnCopy&&edits.some(e=>e.sheet!==sheet))throw Error('복제할 날짜 시트의 입력만 적용할 수 있습니다.')
      const doc=await copySheet(pkg,book,rels,types,list,sheet,copyTo)
      resetTransactions(doc,clearOnCopy||[])
      changed.set(copyTo,doc)
    }
    const target=name=>copyTo&&name===sheet?copyTo:name
    async function editDoc(name){
      if(changed.has(name))return changed.get(name)
      const info=list.find(t=>t.name===name)
      if(!info)throw Error('원본에서 대상 시트를 찾지 못했습니다.')
      const doc=parse(await pkg.text(info.path))
      editable(doc)
      changed.set(name,doc)
      return doc
    }
    for(const item of edits)setValue(await editDoc(target(item.sheet)),item)
    const plans=new Map()
    for(const item of rowVisibility){
      const name=target(item.sheet)
      for(const hidden of [false,true])for(const r of (hidden?item.hide:item.show)||[]){
        if(!Number.isInteger(r)||r<1||r>1048576)throw Error('유효하지 않은 행 위치입니다.')
        if(!plans.has(name))plans.set(name,new Map())
        const plan=plans.get(name)
        if(plan.has(r)&&plan.get(r)!==hidden)throw Error('같은 행을 동시에 표시하고 숨길 수 없습니다.')
        plan.set(r,hidden)
      }
    }
    for(const [name,plan] of plans)setRowVisibility(await editDoc(name),plan)
    const active=copyTo||sheet
    // Ignore cache entries for sheets outside this edit, even if later selected.
    for(const item of formulaCaches){
      const name=target(item.sheet)
      if(changed.has(name))cacheTotals(changed.get(name),item.values)
      else if(item.external===true)cacheTotals(await editDoc(name),item.values)
    }
    if(formulaCache&&changed.has(active))cacheTotals(changed.get(active),formulaCache)
    const index=list.findIndex(t=>t.name===active&&!['hidden','veryHidden'].includes(get(t.node,'state')))
    if(index>=0){
      const v=one(book,'workbookView')
      if(v)v.setAttribute('activeTab',index)
      for(const item of list){
        if(!/\/worksheet$/.test(get(item.rel,'Type')))continue
        if(!changed.has(item.name)){
          const text=await pkg.text(item.path)
          if(item.name!==active&&!text.includes('tabSelected='))continue
          changed.set(item.name,parse(text))
        }
        const sv=one(changed.get(item.name),'sheetView')
        if(sv){
          if(item.name===active)sv.setAttribute('tabSelected','1')
          else sv.removeAttribute('tabSelected')
        }
      }
    }
    for(const [name,doc] of changed)await pkg.write(list.find(t=>t.name===name).path,xml(doc))
    // Eliminate stale chain entries after cloning. Preserve formula nodes and let Excel
    // update dependent cells (including native functions) when the copy opens.
    for(const rel of tag(rels,'Relationship'))if(get(rel,'Type').endsWith('/calcChain')){
      const path=part(wb,get(rel,'Target'))
      pkg.entries.delete(path)
      for(const n of tag(types,'Override'))if(get(n,'PartName')==='/'+path)n.remove()
      rel.remove()
    }
    let calc=one(book,'calcPr')
    if(!calc){
      const root=book.documentElement
      calc=element(root,'calcPr')
      const after=['oleSize','customWorkbookViews','pivotCaches','smartTagPr','smartTagTypes','webPublishing','fileRecoveryPr','webPublishObjects','extLst']
      root.insertBefore(calc,Array.from(root.children).find(n=>after.includes(n.localName))||null)
    }
    calc.setAttribute('fullCalcOnLoad','1');calc.setAttribute('forceFullCalc','1');calc.setAttribute('calcMode','auto')
    await pkg.write(wb,xml(book))
    await pkg.write(relsPath,xml(rels))
    await pkg.write('[Content_Types].xml',xml(types))
    return pkg.blob(/\.xlsm$/i.test(file.name)?'application/vnd.ms-excel.sheet.macroEnabled.12':'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
  }
  return {create}
})()
