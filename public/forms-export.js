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
    // New worksheets and verified, user-approved carry-over corrections only.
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
  // Rebuild an independent annual ledger from the edited worksheet only.
  // No archive entries, names, macros or relationships are copied wholesale.
  async function singleSheet(pkg,book,list,plan,source){
    const {sheet,copyTo,edits=[]}=plan
    const main='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
    const rel='http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    const p='http://schemas.openxmlformats.org/package/2006/'
    const check=x=>{if(!x)throw Error('독립 시트로 분리할 수 없는 양식입니다. 원본과 셀 참조를 확인하세요.')}
    check(source.documentElement.namespaceURI===main)
    const index=list.findIndex(t=>t.name===sheet),local=String(index)
    const quote=n=>"'"+n.replaceAll("'","''")+"'!"
    const areas=tag(book,'definedName').filter(n=>get(n,'localSheetId')===local&&get(n,'name')==='_xlnm.Print_Area')
    check(areas.length<=1)
    let area='',inside=()=>true
    if(areas.length){
      const expr=areas[0].textContent.trim()
      const prefix=[quote(sheet),sheet+'!'].find(v=>expr.startsWith(v))
      check(prefix)
      area=expr.slice(prefix.length)
      const bounds=area.replaceAll('$','').split(':')
      check(bounds.length===2&&bounds.every(coord)&&colNum(bounds[0])<=colNum(bounds[1])&&number(bounds[0])<=number(bounds[1]))
      inside=a=>colNum(a)>=colNum(bounds[0])&&colNum(a)<=colNum(bounds[1])&&number(a)>=number(bounds[0])&&number(a)<=number(bounds[1])
      // Old notes outside the printed form are not part of the new year.
      check(edits.every(e=>!e.raw||inside(e.addr)))
    }
    const shared='xl/sharedStrings.xml'
    const strings=pkg.entries.has(shared)?tag(parse(await pkg.text(shared)),'si'):[]
    const doc=parse('<worksheet xmlns="'+main+'"/>')
    const allowed={
      sheetPr:'',tabColor:'rgb indexed theme tint',outlinePr:'summaryBelow summaryRight',pageSetUpPr:'fitToPage autoPageBreaks',
      dimension:'ref',sheetViews:'',sheetView:'showGridLines showZeros view zoomScale zoomScaleNormal zoomScalePageLayoutView zoomScaleSheetLayoutView',
      pane:'xSplit ySplit topLeftCell activePane state',sheetFormatPr:'baseColWidth defaultColWidth defaultRowHeight customHeight zeroHeight outlineLevelRow outlineLevelCol',
      cols:'',col:'min max width style hidden bestFit customWidth outlineLevel collapsed',sheetData:'',
      row:'r s customFormat ht customHeight hidden outlineLevel collapsed thickTop thickBot',c:'r s t',
      mergeCells:'count',mergeCell:'ref',printOptions:'horizontalCentered verticalCentered headings gridLines gridLinesSet',
      pageMargins:'left right top bottom header footer',pageSetup:'paperSize scale fitToHeight fitToWidth orientation firstPageNumber useFirstPageNumber pageOrder blackAndWhite horizontalDpi verticalDpi',
      rowBreaks:'count manualBreakCount',colBreaks:'count manualBreakCount',brk:'id min max man'
    }
    const copied=new Set(),masters=new Set(),dependents=new Set()
    function inline(c,si){
      check(si)
      c.setAttribute('t','inlineStr')
      const item=element(c,'is')
      c.appendChild(item)
      for(const child of si.children){
        if(!['t','r'].includes(child.localName)||child.namespaceURI!==main)continue
        item.appendChild(doc.importNode(child,true))
      }
    }
    function contents(c,original){
      const addr=get(c,'r'),type=get(c,'t')
      check(coord(addr)&&number(addr)===+get(c.parentNode,'r')&&!copied.has(addr))
      copied.add(addr)
      if(!inside(addr)){c.removeAttribute('t');return}
      const v=one(original,'v'),f=one(original,'f')
      if(f){
        const expr=f.textContent.trim()
        if(expr.includes('!')||expr.includes('[')){
          // Two ancillary notes in the monthly forms point backwards.
          // Keep their numeric snapshot, never the link to last year's file.
          if(/^\d{4}\.\d\d$/.test(copyTo)&&['W16','AE10'].includes(addr)){
            c.removeAttribute('t')
            if((!type||type==='n')&&v?.textContent.trim()&&Number.isFinite(+v.textContent))
              c.appendChild(element(c,'v')).textContent=v.textContent
            return
          }
          throw Error(addr+' 수식은 다른 시트 또는 파일을 참조합니다. 새 장부를 만들지 않았습니다.')
        }
        const kind=get(f,'t'),id=get(f,'si')
        check(['','normal','shared'].includes(kind))
        if(kind==='shared'){
          check(/^\d+$/.test(id))
          if(expr){check(!masters.has(id));masters.add(id)}
          else dependents.add(id)
        }else check(expr)
        // Only local arithmetic and SUM are used by these ledgers. Do not
        // leave references to a removed defined name or off-page note.
        const rest=expr.toUpperCase().replace(/\$/g,'').replace(/SUM(?=\s*\()/g,'').replace(/[A-Z]{1,3}[1-9]\d*/g,a=>{
          check(coord(a)&&inside(a))
          return ''
        })
        if(!/^[\d\s()+\-*/.,:]*$/.test(rest))throw Error(addr+' 수식을 별도 파일에서 계산할 수 없습니다.')
        const node=element(c,'f')
        if(kind==='shared')for(const k of ['t','si','ref'])if(f.hasAttribute(k))node.setAttribute(k,get(f,k))
        c.appendChild(node).textContent=expr
      }
      if(type==='s'){
        check(!f&&v&&/^\d+$/.test(v.textContent))
        inline(c,strings[+v.textContent])
      }else if(type==='inlineStr'){
        check(!f)
        inline(c,one(original,'is'))
      }else if(v)c.appendChild(element(c,'v')).textContent=v.textContent
    }
    function copy(parent,original){
      for(const child of original.children){
        const key=child.localName
        if(child.namespaceURI!==main||!Object.hasOwn(allowed,key))continue
        const node=parent.appendChild(element(parent,key))
        for(const k of allowed[key].split(' '))if(k&&child.hasAttribute(k))node.setAttribute(k,get(child,k))
        if(key==='sheetView'){node.setAttribute('workbookViewId','0');node.setAttribute('tabSelected','1')}
        if(key==='c')contents(node,child)
        else copy(node,child)
      }
    }
    copy(doc.documentElement,source.documentElement)
    check(copied.size&&[...dependents].every(id=>masters.has(id)))
    const result=parse('<workbook xmlns="'+main+'" xmlns:r="'+rel+'"/>'),root=result.documentElement
    const old=one(book,'workbookPr')
    if(old&&['true','1'].includes(get(old,'date1904')))root.appendChild(element(root,'workbookPr',{date1904:'1'}))
    const sheets=root.appendChild(element(root,'sheets'))
    const tab=sheets.appendChild(element(sheets,'sheet',{name:copyTo,sheetId:'1'}))
    tab.setAttributeNS(rel,'r:id','rId1')
    if(area){
      const names=root.appendChild(element(root,'definedNames'))
      names.appendChild(element(names,'definedName',{name:'_xlnm.Print_Area',localSheetId:'0'})).textContent=quote(copyTo)+area
    }
    root.appendChild(element(root,'calcPr',{fullCalcOnLoad:'1',forceFullCalc:'1',calcMode:'auto'}))
    const parts=[['workbook.xml','officeDocument','spreadsheetml.sheet.main'],['worksheets/sheet1.xml','worksheet','spreadsheetml.worksheet']]
    const data={'xl/workbook.xml':xml(result),'xl/worksheets/sheet1.xml':xml(doc)}
    for(const item of [['styles.xml','styles','spreadsheetml.styles'],['theme/theme1.xml','theme','theme']]){
      const path='xl/'+item[0]
      if(!pkg.entries.has(path))continue
      const content=await pkg.text(path)
      check(!/<!DOCTYPE/i.test(content))
      parts.push(item)
      data[path]=content
    }
    const links=ids=>`<Relationships xmlns="${p}relationships">${ids.map(i=>`<Relationship Id="rId${i}" Type="${rel}/${parts[i][1]}" Target="${i?'':'xl/'}${parts[i][0]}"/>`).join('')}</Relationships>`
    data['_rels/.rels']=links([0])
    data['xl/_rels/workbook.xml.rels']=links(parts.map((_,i)=>i).slice(1))
    data['[Content_Types].xml']=`<Types xmlns="${p}content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${parts.map(([path,,mime])=>`<Override PartName="/xl/${path}" ContentType="application/vnd.openxmlformats-officedocument.${mime}+xml"/>`).join('')}</Types>`
    pkg.entries.clear()
    for(const [path,content] of Object.entries(data))await pkg.write(path,content)
    return pkg.blob('application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
  }
  // Expand only a verified ledger. Reuse hidden slots first. For a full
  // template, insert before the subtotal, retaining the parallel columns.
  function expandFunds(doc,book,name,config){
    editable(doc)
    const {site,at,slot,tag:label,detail}=config
    const fail=n=>{throw Error('계좌 행을 추가하지 않았습니다. 자금현황의 합계와 병합 범위를 확인하세요. (검사 '+n+')')}
    const table=one(doc,'sheetData'),row=r=>tag(table,'row').find(n=>+get(n,'r')===r)
    const limit=detail?34:site?22:7,first=site?7:5
    const sums=detail?['S']:site?['K','O','S']:['E','F','G']
    const total=row(at)
    if(!total||at<=first||at>=(detail?348:90)||!label||label.length>160)fail(1)
    const sumCells=sums.map(c=>tag(total,'c').find(x=>get(x,'r')===c+at))
    if(!sumCells.every(x=>x&&one(x,'f')&&/^SUM\(/i.test(one(x,'f').textContent)))fail(2)
    const merges=one(doc,'mergeCells'),dest=slot||at
    if(!merges)fail(3)
    let source=detail||dest-1
    while(!detail&&source>=first&&!tag(row(source)||table,'c').some(x=>get(x,'r')===sums[2]+source&&one(x,'f')))source--
    if(source<first||!row(source))fail(4)
    const sample=row(source)
    const blocks=tag(merges,'mergeCell').filter(m=>{
      const ref=get(m,'ref').split(':')
      return number(ref[0])===source&&number(ref[1])===source&&colNum(ref[1])<=limit
    })
    if(!slot){
      const shift=s=>s.replace(/(\$?[A-Z]{1,3}\$?)(\d+)\b/g,(v,c,n)=>+n>=at?c+(+n+1):v)
      if(one(doc,'tableParts')||one(doc,'dataValidations'))fail(5)
      for(const f of tag(doc,'f')){
        if(get(f,'t')==='shared'){
          if(get(f,'ref')===get(f.parentNode,'r')){
            for(const attr of ['t','ref','si'])f.removeAttribute(attr)
          }else if(number(get(f.parentNode,'r'))<at&&shift(f.textContent)===f.textContent&&shift(get(f,'ref'))===get(f,'ref'))continue
        }
        if(get(f,'t')&&get(f,'t')!=='normal')fail(6)
        if(f.textContent.includes('!'))continue
        if(/["\[\]]/.test(f.textContent))fail(7)
        f.textContent=shift(f.textContent)
      }
      for(const cell of sumCells){
        const f=one(cell,'f'),old=f.textContent
        f.textContent=old.replace(/(:\$?[A-Z]+\$?)(\d+)\)/,(_,c,n)=>+n===at-1?c+at+')':fail(8))
        if(old===f.textContent)fail(9)
      }
      for(const node of tag(doc,'row')){
        const r=+get(node,'r')
        if(r<at)continue
        node.setAttribute('r',r+1)
        for(const c of tag(node,'c'))c.setAttribute('r',shift(get(c,'r')))
      }
      for(const key of ['mergeCell','dimension','hyperlink','autoFilter','conditionalFormatting','selection']){
        for(const el of tag(doc,key))for(const attr of ['ref','sqref','activeCell'])
          if(get(el,attr))el.setAttribute(attr,shift(get(el,attr)))
      }
      for(const def of tag(book,'definedName')){
        const prefix="'"+name.replaceAll("'","''")+"'!"
        if(def.textContent.startsWith(prefix))def.textContent=prefix+shift(def.textContent.slice(prefix.length))
      }
      const fresh=sample.cloneNode(false)
      fresh.setAttribute('r',at)
      table.insertBefore(fresh,total)
    }else{
      const spare=row(slot)
      if(!site||!spare||slot>=at||slot<first||tag(spare,'c').some(c=>colNum(get(c,'r'))<=limit&&(one(c,'v')||one(c,'is')||one(c,'f'))))fail(10)
      for(const m of tag(merges,'mergeCell')){
        const [a,b]=get(m,'ref').split(':')
        if(number(a)<=slot&&number(b)>=slot&&colNum(a)<=limit){
          if(number(a)!==slot||number(b)!==slot||colNum(b)>limit)fail(11)
          m.remove()
        }
      }
    }
    const destRow=row(dest)
    destRow.removeAttribute('hidden')
    destRow.removeAttribute('spans')
    for(const cell of tag(sample,'c')){
      const addr=get(cell,'r')
      if(colNum(addr)>limit)continue
      const c=cellNode(doc,addr.replace(/\d+$/,dest))
      if(get(cell,'s'))c.setAttribute('s',get(cell,'s'))
    }
    for(const m of blocks){
      const clone=m.cloneNode(false)
      clone.setAttribute('ref',get(m,'ref').replace(/\d+/g,dest))
      merges.appendChild(clone)
    }
    if(detail&&!blocks.some(m=>get(m,'ref').startsWith('A')))
      merges.appendChild(element(merges,'mergeCell',{ref:'A'+dest+':B'+dest}))
    merges.setAttribute('count',tag(merges,'mergeCell').length)
    if(detail)return
    setValue(doc,{addr:'A'+dest,raw:label})
    const opening=site?'G':'D'
    setValue(doc,{addr:opening+dest,raw:0})
    const amount=cellNode(doc,sums[2]+dest)
    amount.removeAttribute('t')
    const f=element(amount,'f'),v=element(amount,'v')
    f.textContent=opening+dest+'+'+sums[0]+dest+'-'+sums[1]+dest
    v.textContent='0'
    amount.replaceChildren(f,v)
  }
  async function create(file,plan){
    const {edits=[],sheet,copyTo,formulaCache,formulaCaches=[],clearOnCopy,resetMonth,rowVisibility=[]}=plan
    const standalone=plan.standalone===true
    if(standalone&&(!copyTo||!/^\d{2,4}\.\d{2}(?:\.\d{2})?$/.test(copyTo)||!/\.xlsx$/i.test(file.name)||
        !Array.isArray(clearOnCopy)||edits.some(e=>e.sheet!==sheet)))throw Error('새 날짜 시트를 만들기 위한 원본 양식을 확인하세요.')
    if(resetMonth?.length&&(copyTo||!/\.xlsx$/i.test(file.name)||!/^\d{4}[.\-]\d\d?$/.test(sheet)))throw Error('해당 월 시트를 확인하세요.')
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
      let doc
      if(standalone){
        const info=list.find(t=>t.name===sheet)
        if(!info||!['','visible'].includes(get(info.node,'state'))||!/\/worksheet$/.test(get(info.rel,'Type'))||
          ['1','true'].includes(one(book,'workbookProtection')?.getAttribute('lockStructure')))throw Error('원본 시트와 통합 문서 보호 설정을 확인하세요.')
        doc=parse(await pkg.text(info.path))
      }else doc=await copySheet(pkg,book,rels,types,list,sheet,copyTo)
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
    if(plan.feeFixes){
      if(!/\.xlsx$/i.test(file.name)||copyTo||standalone||resetMonth||edits.length||formulaCache||formulaCaches.length||rowVisibility.length)
        throw Error('관리비 교정은 다른 편집과 분리해서 실행하세요.')
      for(const fix of plan.feeFixes){
        const doc=await editDoc(fix.sheet)
        const c=tag(doc,'c').find(node=>get(node,'r')===fix.addr)
        if(!c)throw Error('교정할 셀 위치가 변경되었습니다.')
        const f=one(c,'f'),v=one(c,'v')
        if(f?.textContent!==fix.formula||f&&get(f,'t')&&!['normal'].includes(get(f,'t')))
          throw Error('교정할 셀의 수식이 변경되었습니다.')
        if(fix.op==='text'&&!f&&['A52','A3','A12','A14','E17','I37'].includes(fix.addr)&&typeof fix.raw==='string'){
          setValue(doc,fix)
        }else if(fix.op==='cache'&&f&&v&&/^A(3|46)$/.test(fix.addr)&&get(c,'t')==='str'&&typeof fix.raw==='string'){
          v.textContent=fix.raw
        }else if(fix.op==='retire'&&f&&/^(?:[GMS]71|[GMSY]85)$/.test(fix.addr)&&/!#REF!$/.test(f.textContent)&&
          get(c,'t')==='e'&&v?.textContent==='#REF!'&&['1','true'].includes(get(c.parentNode,'hidden'))){
          f.remove();v.remove();c.removeAttribute('t')
        }else if(fix.op==='quantity'&&fix.addr==='E12'&&f?.textContent==='F39'&&v&&Number.isFinite(fix.raw)){
          f.textContent='E10';v.textContent=String(fix.raw)
        }else throw Error(fix.addr+' · 관리비 양식이 달라 저장할 수 없습니다.')
      }
    }
    if(resetMonth?.length)resetTransactions(await editDoc(sheet),resetMonth)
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
    if(plan.addFunds?.length){
      const cut=Math.min(...plan.addFunds.filter(x=>!x.slot).map(x=>x.at))
      if(Number.isFinite(cut)){
        const path=list.find(t=>t.name===active).path
        // References from other sheets or drawing anchors below the insertion
        // point would require a workbook-wide relocation, not a local edit.
        const stop=()=>{throw Error('다른 시트의 참조 또는 개체 위치가 바뀔 수 있어 계좌 추가를 중단했습니다.')}
        if(!copyTo)for(const t of list){
          if(t.name===active||!/\/worksheet$/.test(get(t.rel,'Type')))continue
          const raw=await pkg.text(t.path)
          if(!raw.includes(active))continue
          for(const f of tag(parse(raw),'f')){
            const v=f.textContent
            if(v.includes("'"+active+"'!")||v.includes(active+'!'))stop()
          }
        }
        if(pkg.entries.has(relPath(path))){
          for(const rel of tag(parse(await pkg.text(relPath(path))),'Relationship')){
            if(!/\/(drawing|comments)$/.test(get(rel,'Type')))continue
            const data=parse(await pkg.text(part(path,get(rel,'Target'))))
            if(tag(data,'comment').some(n=>number(get(n,'ref'))>=cut)||tag(data,'row').some(n=>+n.textContent>=cut-1))stop()
          }
        }
      }
      for(const config of plan.addFunds)expandFunds(await editDoc(active),book,active,config)
    }
    if(standalone)return singleSheet(pkg,book,list,plan,changed.get(active))
    const index=list.findIndex(t=>t.name===active&&!['hidden','veryHidden'].includes(get(t.node,'state')))
    if(index>=0&&!plan.feeFixes){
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
    calc.setAttribute('fullCalcOnLoad','1');calc.setAttribute('forceFullCalc','1')
    if(!plan.feeFixes)calc.setAttribute('calcMode','auto')
    await pkg.write(wb,xml(book))
    await pkg.write(relsPath,xml(rels))
    await pkg.write('[Content_Types].xml',xml(types))
    return pkg.blob(/\.xlsm$/i.test(file.name)?'application/vnd.ms-excel.sheet.macroEnabled.12':'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
  }
  return {create}
})()
