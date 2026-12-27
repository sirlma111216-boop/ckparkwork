// Synthetic workbooks only, all packages stay in memory. No server or Excel required.
const assert=require('node:assert/strict')
const {chromium}=require('playwright')
const XLSX=require('../public/vendor/xlsx.full.min.js')
const book=XLSX.utils.book_new()
for(const name of ['12.21','보고','이전','보호']){
  const s=XLSX.utils.aoa_to_sheet([['구분','금액'],['수입',17],['지출'],['참고'],[],[],['총계']])
  s.B7={t:'n',f:'SUM(B2:B6)',v:17}
  s.C7={t:'n',f:'B7+1',v:18}
  s['!ref']='A1:C7'
  s['!rows']=[{},{hpt:16.5},{hpt:15,hidden:true,level:1},{hidden:true}]
  if(name==='보호')s['!protect']={}
  XLSX.utils.book_append_sheet(book,s,name)
}
async function main(){
  const browser=await chromium.launch({channel:'msedge',headless:true,args:['--disable-background-networking']})
  try{
    const p=await browser.newPage()
    await p.route('**/*',route=>route.abort())
    for(const path of ['public/forms-package.js','public/forms-export.js'])await p.addScriptTag({path})
    const result=await p.evaluate(async bytes=>{
      const src=OfficePackage.open(new Uint8Array(bytes))
      const path=n=>'xl/worksheets/sheet'+n+'.xml'
      // Mirror the ledger's drawing -> shared EMF and independent VML/comment/print parts.
      const relNS='http://schemas.openxmlformats.org/officeDocument/2006/relationships'
      const rels=parts=>'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'+
        Object.entries(parts).map(([type,target],i)=>'<Relationship Id="rId'+(i+1)+'" Type="'+relNS+'/'+type+'" Target="'+target+'"/>').join('')+'</Relationships>'
      const original=(await src.text(path(1))).replace('</worksheet>','<drawing r:id="rId1"/><legacyDrawing r:id="rId2"/></worksheet>')
      await src.write(path(1),original)
      await src.write('xl/worksheets/_rels/sheet1.xml.rels',rels({
        drawing:'../drawings/drawing1.xml',vmlDrawing:'../drawings/vmlDrawing1.vml',
        comments:'../comments1.xml',printerSettings:'../printerSettings/printerSettings1.bin'
      }))
      await src.write('xl/drawings/drawing1.xml','<drawing xmlns:r="'+relNS+'" r:embed="rId1"/>')
      await src.write('xl/drawings/_rels/drawing1.xml.rels',rels({image:'../media/image1.emf'}))
      await src.write('xl/media/image1.emf','emf fixture')
      await src.write('xl/drawings/vmlDrawing1.vml','<xml/>')
      await src.write('xl/comments1.xml','<comments/>')
      await src.write('xl/printerSettings/printerSettings1.bin','print fixture')
      const file=new File([src.blob()],'test.xlsx')
      const run=async options=>OfficePackage.open(new Uint8Array(await (await FormExport.create(file,options)).arrayBuffer()))
      const clone=await run({
        sheet:'12.21',copyTo:'12.22',clearOnCopy:['B2'],
        edits:[{sheet:'12.21',addr:'B3',raw:42}],
        rowVisibility:[{sheet:'12.21',show:[3],hide:[2]},{sheet:'12.22',hide:[6,5]}],
        formulaCache:{B7:42},formulaCaches:[{sheet:'12.21',values:{B7:12,C7:43}}]
      })
      const multi=await run({
        sheet:'12.21',edits:[{sheet:'12.21',addr:'B2',raw:28},{sheet:'보고',addr:'B3',raw:7}],
        rowVisibility:[{sheet:'보고',show:[3]}],
        formulaCaches:[{sheet:'12.21',values:{B7:28}},{sheet:'보고',values:{B7:24}},{sheet:'이전',values:{B7:-1}}]
      })
      const only=await (await run({rowVisibility:[{sheet:'보고',hide:[2]}]})).text(path(2))
      const parse=text=>new DOMParser().parseFromString(text,'application/xml')
      const getRows=text=>[...parse(text).querySelectorAll('sheetData > row')].map(row=>[
        row.getAttribute('r'),row.getAttribute('hidden'),row.getAttribute('ht'),row.getAttribute('outlineLevel')
      ])
      const cells=text=>[...parse(text).querySelectorAll('c > f')].map(f=>[f.textContent,f.nextElementSibling.textContent])
      const copy=await clone.text(path(5))
      const errors=[]
      for(const plan of [{sheet:'보호',show:[3]},{sheet:'12.21',show:[0]},{sheet:'12.21',show:[2],hide:[2]}]){
        try{await run({rowVisibility:[plan]})}catch(error){errors.push(error.message)}
      }
      const parts=await clone.text('xl/worksheets/_rels/sheet5.xml.rels')
      const targets=[...parse(parts).querySelectorAll('Relationship')].map(r=>r.getAttribute('Target').slice(1))
      return {
        unchanged:await clone.text(path(1))===original,rows:getRows(copy),source:getRows(original),totals:cells(copy),
        cleared:!parse(copy).querySelector('c[r="B2"] v'),value:parse(copy).querySelector('c[r="B3"] v').textContent,
        targets,independent:targets.every(t=>clone.entries.has(t)&&!src.entries.has(t)),
        imageLink:await clone.text('xl/drawings/_rels/drawing2.xml.rels'),image:await clone.text('xl/media/image1.emf'),
        multi:await Promise.all([1,2,3].map(async i=>cells(await multi.text(path(i)))[0][1])),
        reportRow:getRows(await multi.text(path(2)))[2],errors,
        hiddenValue:parse(only).querySelector('row[r="2"][hidden="1"] c[r="B2"] v').textContent
      }
    },Array.from(XLSX.write(book,{type:'buffer',bookType:'xlsx'})))
    assert.ok(result.unchanged&&result.cleared)
    assert.equal(result.value,'42')
    assert.equal(result.hiddenValue,'17')
    const [header,income,expense,note,total]=result.source
    assert.equal(expense[1],'1')
    assert.ok(income[2]&&expense[2]&&expense[3]&&note[1])
    assert.deepEqual(result.rows,[header,['2','1',...income.slice(2)],['3',null,...expense.slice(2)],note,
      ['5','1',null,null],['6','1',null,null],total])
    assert.deepEqual(result.reportRow,['3',null,...expense.slice(2)])
    assert.deepEqual(result.totals,[['SUM(B2:B6)','42'],['B7+1','43']])
    assert.deepEqual(result.multi,['28','24','17'])
    assert.equal(result.targets.length,4)
    assert.ok(result.independent)
    assert.match(result.imageLink,/\.\.\/media\/image1\.emf/)
    assert.equal(result.image,'emf fixture')
    assert.equal(result.errors.length,3)
    assert.match(result.errors[0],/보호된 시트/)
    console.log('PASS: row visibility, cloned drawing, per-sheet cached totals, protection')
  }finally{await browser.close()}
}
main().catch(error=>{console.error(error);process.exitCode=1})
