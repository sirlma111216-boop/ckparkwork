'use strict'
const assert=require('node:assert/strict'),{test}=require('node:test')
const fs=require('node:fs')
const X=global.XLSX=require('../public/vendor/xlsx.full.min.js')
global.self=global
global.OfficePackage=Function(fs.readFileSync(require.resolve('../public/forms-package.js'),'utf8')+';return OfficePackage')()
require('../public/sheet-style.js')
const sample=bookType=>{
  const book=X.utils.book_new()
  X.utils.book_append_sheet(book,X.utils.aoa_to_sheet([['Heading',1],['Cell',2]]),'Template')
  return X.write(book,{bookType,type:'buffer'})
}
// A synthetic EMF containing only literal role labels, no graphics or real data.
function emf(){
  const labels=['담당','팀장','대표']
  const b=Buffer.alloc(88+labels.length*96)
  b.writeUInt32LE(1,0);b.writeUInt32LE(88,4);b.writeUInt32LE(0x464d4520,40)
  labels.forEach((s,i)=>{
    const p=88+i*96
    b.writeUInt32LE(84,p);b.writeUInt32LE(96,p+4)
    b.writeUInt32LE(45*i,p+36);b.writeUInt32LE(6,p+40)
    b.writeUInt32LE(s.length,p+44);b.writeUInt32LE(76,p+48)
    b.write(s,p+76,'utf16le')
  })
  return b
}
async function fixture(){
  const pkg=OfficePackage.open(sample('xlsx'))
  await pkg.write('xl/styles.xml','<styleSheet><borders><border/><border><left style="thin"><color rgb="FF002244"/></left><bottom style="hair"/></border><border><right style="double"/><top/></border></borders></styleSheet>')
  await pkg.write('xl/worksheets/sheet1.xml','<worksheet><sheetData><row r="1"><c r="A1" s="1"/><c r="B1" s="2"/></row><row r="2"><c r="A2" s="3"/></row></sheetData><drawing r:id="id"/></worksheet>')
  await pkg.write('xl/worksheets/_rels/sheet1.xml.rels','<Relationships><Relationship Target="../drawings/item.xml" Id="id"/></Relationships>')
  await pkg.write('xl/drawings/item.xml','<xdr:wsDr><xdr:oneCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:row>0</xdr:row><xdr:colOff>0</xdr:colOff><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="1428750" cy="571500"/><xdr:pic><a:blip r:embed="id"/></xdr:pic></xdr:oneCellAnchor></xdr:wsDr>')
  await pkg.write('xl/drawings/_rels/item.xml.rels','<Relationships><Relationship Id="id" Target="../media/p.emf"/></Relationships>')
  await pkg.writeBytes('xl/media/p.emf',emf())
  const bytes=new Uint8Array(await pkg.blob().arrayBuffer())
  const wb={Sheets:{Template:{'!rows':[{hpt:30},{hpt:15}],'!cols':[{width:10},{width:10}],'!merges':[X.utils.decode_range('A1:B1')]}},
    SheetNames:['Template'],Styles:{
      Fonts:[{name:'돋움',sz:11},{name:'굴림체',sz:12,bold:1,color:{rgb:'FF006699'}},{name:'x;position:absolute',color:{rgb:'url(attacker)'}}],
      Fills:[{}, {patternType:'solid',fgColor:{theme:0,tint:-0.15}}],
      CellXf:[{}, {fontId:1,borderId:1,fillId:1,alignment:{horizontal:'center',vertical:'center',wrapText:true}},
        {borderId:2},{fontId:2,alignment:{horizontal:'center;color:red'}}]},
    Themes:{themeElements:{clrScheme:[{rgb:'FFFFFF'}]}}}
  return {bytes,wb}
}
test('OOXML widths, height, fill, font, alignment and far merged border come from the workbook',async()=>{
  const {bytes,wb}=await fixture()
  const codec=await SheetStyle.open(bytes,wb)
  const view=await codec.sheet('Template'),css=view.styles[view.cells.A1]
  assert.equal(await codec.sheet('Template'),view)
  assert.deepEqual(view.widths,{0:90,1:90})
  assert.deepEqual(view.heights,{0:40,1:20})
  for(const token of ['font-size:16px','font-weight:700','color:#006699','text-align:center','vertical-align:middle',
    'white-space:pre-wrap','background-color:#d9d9d9','border-bottom:1px dotted','border-left:1px solid #002244','border-right:3px double'])assert.ok(css.includes(token),token)
  assert.doesNotMatch(view.styles.join(''),/position:|url\(|color:red/)
  assert.deepEqual(view.approvals,[{c:0,r:0,endC:2,endR:2,x:0,y:0,width:150,height:60,labels:['담당','팀장','대표']}])
})
test('a signature anchored to two cells uses the actual row heights and column widths',async()=>{
  const {bytes,wb}=await fixture(),pkg=OfficePackage.open(bytes)
  const path='xl/drawings/item.xml'
  const xml=(await pkg.text(path)).replaceAll('oneCellAnchor','twoCellAnchor').replace(/<xdr:ext[^>]*>/,
    '<xdr:to><xdr:col>1</xdr:col><xdr:row>1</xdr:row><xdr:colOff>571500</xdr:colOff><xdr:rowOff>190500</xdr:rowOff></xdr:to>')
  await pkg.write(path,xml)
  const view=await (await SheetStyle.open(new Uint8Array(await pkg.blob().arrayBuffer()),wb)).sheet('Template')
  assert.deepEqual(view.approvals,[{c:0,r:0,endC:2,endR:2,x:0,y:0,width:150,height:60,labels:['담당','팀장','대표']}])
})
test('external objects and malformed EMF do not become content or erase formatting',async()=>{
  const {bytes,wb}=await fixture()
  const pkg=OfficePackage.open(bytes)
  for(const outside of [false,true]){
    if(outside)await pkg.write('xl/drawings/_rels/item.xml.rels','<Relationships><Relationship Id="id" TargetMode="External" Target="../media/p.emf"/></Relationships>')
    const blob=emf()
    if(!outside)blob.writeUInt32LE(0xffffffff,88+48)
    await pkg.writeBytes('xl/media/p.emf',blob)
    const view=await (await SheetStyle.open(new Uint8Array(await pkg.blob().arrayBuffer()),wb)).sheet('Template')
    assert.equal(view.approvals.length,0)
    assert.ok(view.styles[view.cells.A1].includes('font-weight:700'))
  }
})
test('BIFF8 keeps formatting on both string and number records without touching the source',async()=>{
  const b=sample('xls'),orig=Buffer.from(b)
  const wb=X.read(b,{type:'buffer',cellStyles:true})
  const input=new Uint8Array(b)
  const view=await (await SheetStyle.open(input,wb)).sheet('Template')
  assert.deepEqual(Buffer.from(input),orig)
  for(const addr of ['A1','B1','A2','B2'])assert.match(view.styles[view.cells[addr]],/font-size:\d+px;/)
  assert.ok(!view.limited)
})
test('unsupported input can still display dimensions, with an explicit limit',async()=>{
  const {wb}=await fixture()
  const view=await (await SheetStyle.open(new Uint8Array([1,2]),wb)).sheet('Template')
  assert.ok(view.limited)
  assert.equal(view.heights[1],20)
})
test('large, mostly formatted blank worksheets provide sparse 180 by 40 style tiles including the final row',async()=>{
  const {bytes,wb}=await fixture(),pkg=OfficePackage.open(bytes)
  const rows=[]
  for(let r=1;r<=61000;r++)rows.push('<row r="'+r+'"><c r="A'+r+'" s="1"/>'+(r===1?'<c r="B1" s="2"/>':'')+'</row>')
  rows.push('<row r="1048576"><c r="XFD1048576" s="2"/></row>')
  await pkg.write('xl/worksheets/sheet1.xml','<worksheet><sheetData>'+rows.join('')+'</sheetData></worksheet>')
  const view=await (await SheetStyle.open(new Uint8Array(await pkg.blob().arrayBuffer()),wb)).sheet('Template')
  assert.ok(!view.limited)
  assert.deepEqual(view.cells,{})
  assert.equal(view.styleBlocks.length,Math.ceil(61000/180)+1)
  assert.equal(view.styleTile('0:0').A180,1)
  assert.equal(view.styleTile('1:0').A181,1)
  assert.match(view.styles[view.styleTile('0:0').A1],/border-right:3px double/)
  assert.equal(view.styleTile('338:0').A61000,1)
  assert.equal(view.styleTile('5825:409').XFD1048576,2)
})
test('a worksheet with unreadable XML returns an explicit integrity warning to block unsafe writes',async()=>{
  const {bytes,wb}=await fixture(),pkg=OfficePackage.open(bytes)
  await pkg.writeBytes('xl/worksheets/sheet1.xml',new Uint8Array([0x80,0x81]))
  const view=await (await SheetStyle.open(new Uint8Array(await pkg.blob().arrayBuffer()),wb)).sheet('Template')
  assert.equal(view.integrityError,true)
  assert.equal(view.limited,true)
  assert.deepEqual(view.cells,{})
})
