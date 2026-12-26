// Entire nested folder + copy import, without any user file or real D1 connection.
const assert=require('node:assert/strict')
const run=require('./excel-browser.cjs')
run(async({p,file,valid,writes,add})=>{
  p.setDefaultTimeout(65000)
  const sample=file('자료.xlsx',[['지출일','항목'],['2026-12-01','테스트']])
  await p.evaluate(async bytes=>{
    const root=await (await navigator.storage.getDirectory()).getDirectoryHandle('전체 자료',{create:true})
    const data=new Uint8Array(bytes)
    for(let i=0;i<5;i++){
      const dir=await root.getDirectoryHandle('상가'+i,{create:true})
      for(let n=0;n<25;n++){
        const handle=await dir.getFileHandle('지출결의서(2026.12)-'+n+'.xlsx',{create:true})
        const w=await handle.createWritable()
        await w.write(data)
        await w.close()
      }
    }
    window.showDirectoryPicker=async()=>root
  },Array.from(sample.buffer))
  await p.click('#xf-open')
  await p.waitForFunction(()=>ExcelLinks.rows.size===125&&ExcelLinks.docs().length===125&&[...ExcelLinks.rows.values()].every(r=>r.checked))
  assert.equal(await p.locator('#xf-panel').getByText(/125개 등록/).count(),1)
  assert.match(await p.innerText('#xl-month-files'),/125개/)
  await p.click('#xf-browse')
  assert.match(await p.innerText('#xf-count'),/125개/)
  await p.click('#xf-close')
  assert.equal(writes(),0)
  await valid()
  await p.click('#xf-forget')
  await p.waitForFunction(()=>ExcelLinks.rows.size===0)
  const list=Array.from({length:151},(_,i)=>file('병원_지출결의서(2026.12)-'+i+'.xlsx',[['지출일','항목'],['2026-12-01',i]]))
  await p.evaluate(()=>{const d=document.getElementById('xl-drop').closest('details');if(d)d.open=true})
  await add(list)
  assert.equal(await p.evaluate(()=>Object.keys(db.excel).length),151)
  assert.match(await p.innerText('#xl-month-files'),/151개/)
  await valid()
  console.log('PASS 125 workbooks, 5 nested folders, single registration. 151 distinct copies in one action.')
},[1350]).catch(err=>{console.error(err.stack.slice(0,750));process.exit(1)})
