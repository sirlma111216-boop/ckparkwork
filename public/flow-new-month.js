// Only the recognized two-row-per-day hospital form may seed a later month.
// This builder has no filesystem handles. It returns an entirely new XLSX.
;(()=>{
  'use strict'
  const main='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
  const rel='http://schemas.openxmlformats.org/officeDocument/2006/relationships'
  const pkg='http://schemas.openxmlformats.org/package/2006/'
  const pre='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
  const check=ok=>{if(!ok)throw Error('월간 장부의 기간, 열 구성 또는 서식이 확인된 양식과 다릅니다. 새 파일을 만들지 않았습니다.')}
  const tag=(doc,key)=>Array.from(doc.getElementsByTagNameNS('*',key))
  const attr=(el,key)=>el.getAttribute(key)||''
  function parse(text){
    check(!/<!DOCTYPE/i.test(text))
    const doc=new DOMParser().parseFromString(text,'application/xml')
    check(!tag(doc,'parsererror').length)
    return doc
  }
  const digest=async text=>Array.from(new Uint8Array(await crypto.subtle.digest('SHA-256',new TextEncoder().encode(text))),n=>n.toString(16).padStart(2,'0')).join('')
  // The original contains 61,589 named styles. All 225 cell formats use
  // only the first two parents. Keep these two and the original format IDs.
  function compact(text){
    const xf=text.match(/<cellStyleXfs count="\d+">(<xf [^>]*><alignment vertical="center"\/><\/xf><xf [^>]*><alignment vertical="center"\/><\/xf>)/)
    const names=[0,1].map(id=>text.match(new RegExp('<cellStyle name="[^"]*" xfId="'+id+'"[^>]*/>'))?.[0])
    check(xf&&names.every(Boolean))
    return text.replace(/<cellStyleXfs [\s\S]*?<\/cellStyleXfs>/,'<cellStyleXfs count="2">'+xf[1]+'</cellStyleXfs>')
      .replace(/<cellStyles [\s\S]*?<\/cellStyles>/,'<cellStyles count="2">'+names.join('')+'</cellStyles>')
  }
  // These signatures cover fixed captions and merged ranges only. No
  // transaction, account balance or employee data is used as a signature.
  const fields=[
    'A1 B4 C4 D4 E4 F4 G4 H4 O4 A5 B5 C5 D5 E5 F5 G5 H5 N5 O5 Q5 H6 J6 L6 M6 H7 I7 J7 K7 O7 P7 A78 D83 F83 C84 D84 C85 D85 D86 D87 D88',
    'A1 A4 B4 C4 D4 E4 F4 A153'
  ]
  const captions=['f345f128ecc6b74d9bb9358bd9470d5afcb9d54847d6c122324dd62e9b0c22aa','ededb3c041cb321d953bc85599947bcebc6b7698b541ddf07cfd416fab1956b9']
  const merges=['fda5e8df8de0627deec20c78e2bc66e6811e7c474e96d935c81d6f9aba54ad1f','82e7fc918e9d3f27a400154682537daf183a9038b3bbf84321192ebc5a698dfe']
  function formulas(i){
    if(i)return {E153:'SUM(E5:E152)'}
    const result={G83:'M78',G84:'B78+C78+D78+E78+G78+F78+I78+K78+P78+N78',H84:'E84+E85+E86+E87',I84:'G84-H84',G85:'SUM(G83:G84)'}
    for(let r=8;r<=76;r+=2){
      result['Q'+r]=[...'BCDEFGIKLMNP'].flatMap(c=>'IKLP'.includes(c)?[c+r,c+(r+1)]:[c+r]).join('+')
    }
    for(const c of 'BCDEFGHIJKLMNOPQ')result[c+78]=`SUM(${c}8:${c}77)`
    return result
  }
  function add(el,key,text){
    const child=el.ownerDocument.createElementNS(main,key)
    if(text!=null)child.textContent=String(text)
    el.appendChild(child)
    return child
  }
  const textOf=el=>tag(el,'t').map(t=>t.textContent).join('')
  async function rebuild(sheet,i,strings,period,ym){
    check(sheet.documentElement.namespaceURI===main&&!tag(sheet,'sheetProtection').length)
    const cells=new Map()
    for(const c of tag(sheet,'c')){
      const a=attr(c,'r')
      check(!cells.has(a)&&/^[A-Q]\d+$/.test(a)&&+a.slice(1)===+attr(c.parentElement,'r'))
      cells.set(a,c)
    }
    const get=a=>{check(cells.has(a));return cells.get(a)}
    const read=a=>{
      const c=get(a)
      check(!tag(c,'f').length)
      if(attr(c,'t')==='inlineStr')return textOf(c)
      const v=tag(c,'v')[0]?.textContent
      check(attr(c,'t')==='s'&&v&&strings[v]!=null)
      return strings[v]
    }
    const labels=fields[i].split(' '),values=labels.map(read)
    check(await digest(JSON.stringify(values))===captions[i])
    check(read('A2').trim()===`(${period})`)
    const ranges=tag(sheet,'mergeCell').map(m=>attr(m,'ref')).sort()
    check(await digest(ranges.join(' '))===merges[i])
    const sums=formulas(i)
    for(const [a,f] of Object.entries(sums)){
      const node=tag(get(a),'f')[0]
      check(node&&(node.textContent===f||!node.textContent&&attr(node,'t')==='shared'))
    }
    const [year,month]=ym.split('-').map(Number)
    const start=Date.UTC(year,month-1,1)/86400000+25569,days=new Date(Date.UTC(year,month,0)).getUTCDate()
    const end=7+days*2
    // Retain only layout elements. Comments, printer binaries, drawings,
    // links, old formulas with literal amounts and cached values never carry.
    const doc=parse(`<worksheet xmlns="${main}"/>`),root=doc.documentElement
    const allowed={
      sheetPr:'',tabColor:'rgb',pageSetUpPr:'fitToPage',dimension:'ref',
      sheetViews:'',sheetView:'zoomScale zoomScaleNormal workbookViewId',pane:'xSplit ySplit topLeftCell activePane state',
      sheetFormatPr:'defaultRowHeight',cols:'',col:'min max width style bestFit customWidth',
      sheetData:'',row:'r s customFormat ht customHeight thickTop thickBot',c:'r s',
      mergeCells:'count',mergeCell:'ref',printOptions:'horizontalCentered',
      pageMargins:'left right top bottom header footer',pageSetup:'paperSize scale fitToHeight orientation'
    }
    function layout(parent,input){
      for(const el of input.children){
        if(!Object.hasOwn(allowed,el.localName))continue
        const fresh=add(parent,el.localName)
        for(const k of allowed[el.localName].split(' '))if(k&&el.hasAttribute(k))fresh.setAttribute(k,attr(el,k))
        if(el.localName==='row'){
          const r=+attr(el,'r')
          if(!i&&r>end&&r<=77)fresh.setAttribute('hidden','1')
        }
        if(el.localName==='pane')fresh.setAttribute('topLeftCell',i?'A5':'B8')
        if(el.localName==='c')cells.set(attr(el,'r'),fresh)
        else layout(fresh,el)
      }
    }
    layout(root,sheet.documentElement)
    const literal=(a,s)=>{
      const c=get(a)
      c.setAttribute('t','inlineStr')
      add(add(c,'is'),'t',s).setAttributeNS('http://www.w3.org/XML/1998/namespace','xml:space','preserve')
    }
    labels.forEach((a,j)=>literal(a,values[j]))
    literal('A2','('+ym.replace('-','.')+')')
    if(i){
      for(let r=5;r<=152;r++)add(get('A'+r),'v',r-4)
    }else{
      for(let d=0;d<days;d++)add(get('A'+(8+2*d)),'v',start+d)
    }
    for(const [a,f] of Object.entries(sums)){
      add(get(a),'f',f)
      add(get(a),'v',0)
    }
    return pre+new XMLSerializer().serializeToString(root)
  }
  async function create(file,ym){
    check(/^20\d\d-(?:0[1-9]|1[0-2])$/.test(ym)&&file?.size>0&&file.size<=33554432)
    const book=OfficePackage.open(new Uint8Array(await file.arrayBuffer()))
    const wb=parse(await book.text('xl/workbook.xml')),tabs=tag(wb,'sheet')
    check(!tag(wb,'workbookProtection').length&&![...tag(wb,'workbookPr')].some(x=>/^(?:1|true)$/.test(attr(x,'date1904'))))
    check(tabs.length===2||tabs.length===3&&attr(tabs[2],'state')==='hidden'&&/^계좌거래내역\(/.test(attr(tabs[2],'name')))
    const period=attr(tabs[0],'name').match(/^수입\((20\d\d\.(?:0[1-9]|1[0-2]))\)?$/)?.[1]
    check(period&&period.replace('.','-')<ym&&attr(tabs[1],'name')===`지출(${period})`)
    const relationships=tag(parse(await book.text('xl/_rels/workbook.xml.rels')),'Relationship')
    const styles=compact(await book.text('xl/styles.xml')),theme=await book.text('xl/theme/theme1.xml')
    check(await digest(styles)==='66b06ef88d0760be96a8b247c01f156289a8563ad57aaa3b71612a56ab96eb45')
    check(await digest(theme)==='bfc7a6971e5ac9923873bebd7b29133993ad349bbd0251570be203fab25c0a32')
    const shared='xl/sharedStrings.xml'
    const strings=book.entries.has(shared)?tag(parse(await book.text(shared)),'si').map(textOf):[]
    const data={'xl/styles.xml':styles,'xl/theme/theme1.xml':theme}
    const names=['수입','지출'].map(label=>label+'('+ym.replace('-','.')+')')
    for(const i of [0,1]){
      const path='worksheets/sheet'+(i+1)+'.xml'
      const link=relationships.find(r=>attr(r,'Id')===tabs[i].getAttributeNS(rel,'id'))
      check(link&&attr(link,'Target')===path&&!attr(link,'TargetMode')&&['','visible'].includes(attr(tabs[i],'state')))
      data['xl/'+path]=await rebuild(parse(await book.text('xl/'+path)),i,strings,period,ym)
    }
    // Rebuild the package instead of retaining legacy parts or orphaned strings.
    const types=['workbook.xml','worksheets/sheet1.xml','worksheets/sheet2.xml','styles.xml','theme/theme1.xml']
    const roles=['officeDocument','worksheet','worksheet','styles','theme']
    const kinds=['spreadsheetml.sheet.main','spreadsheetml.worksheet','spreadsheetml.worksheet','spreadsheetml.styles','theme']
    const links=ids=>pre+`<Relationships xmlns="${pkg}relationships">${ids.map(n=>`<Relationship Id="rId${n}" Type="${rel}/${roles[n]}" Target="${n?'':'xl/'}${types[n]}"/>`).join('')}</Relationships>`
    data['_rels/.rels']=links([0])
    data['xl/_rels/workbook.xml.rels']=links([1,2,3,4])
    data['[Content_Types].xml']=pre+`<Types xmlns="${pkg}content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${types.map((p,i)=>`<Override PartName="/xl/${p}" ContentType="application/vnd.openxmlformats-officedocument.${kinds[i]}+xml"/>`).join('')}</Types>`
    data['xl/workbook.xml']=pre+`<workbook xmlns="${main}" xmlns:r="${rel}"><sheets>${names.map((name,i)=>`<sheet name="${name}" sheetId="${i+1}" r:id="rId${i+1}"/>`).join('')}</sheets><definedNames><definedName name="_xlnm.Print_Area" localSheetId="1">'${names[1]}'!$A$1:$F$153</definedName></definedNames><calcPr fullCalcOnLoad="1" forceFullCalc="1"/></workbook>`
    book.entries.clear()
    for(const [name,text] of Object.entries(data))await book.write(name,text)
    return book.blob('application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
  }
  window.MonthTemplate={create}
})()
