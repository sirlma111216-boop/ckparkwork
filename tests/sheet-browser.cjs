'use strict'
// Exercise the native sheet editor with a disposable folder and a mocked calendar.
const assert=require('node:assert/strict')
const X=require('../public/vendor/xlsx.full.min.js')
const run=require('./excel-browser.cjs')
function fixture(type,large){
  const wb=X.utils.book_new()
  const sheet=X.utils.aoa_to_sheet([
    ['가상 장부'],['순번','내용','첫 금액','마지막 금액','합계'],
    [1,'SENSITIVE_PERSON',50,30,{f:'SUM(C3:D3)',v:80,t:'n'}],
    [2,'숨김'],[3,'테스트',40,25],['멀리 이어지는 원본 항목명']
  ])
  sheet['!merges']=[X.utils.decode_range('A1:E1')]
  sheet['!cols']=[{wch:7},{wch:24},{wch:14},{wch:14},{wch:14},{wch:10,hidden:true}]
  sheet['!rows']=[{hpt:32},{},{},{hidden:true}]
  sheet.C3.z='#,##0'
  const more=X.utils.aoa_to_sheet([['두 번째 원본 탭'],['변경 전']])
  if(large){
    for(let r=2;r<=5200;r++)for(const col of ['A','B','C','D','E'])more[col+r]={v:r,t:'n'}
    more['!ref']='A1:E5200'
  }
  X.utils.book_append_sheet(wb,sheet,'원래 순서')
  X.utils.book_append_sheet(wb,more,'원본 2')
  return Array.from(X.write(wb,{type:'buffer',bookType:type,bookSST:true}))
}
run(async({p,valid,width,writes})=>{
  const open=async(type,large=false)=>{
    const name='로컬전용 자료.'+type
    const bytes=fixture(type,large)
    const id=await p.evaluate(async({bytes,name})=>{
      const folder=await (await navigator.storage.getDirectory()).getDirectoryHandle('가상 자료',{create:true})
      const handle=await folder.getFileHandle(name,{create:true})
      const s=await handle.createWritable()
      await s.write(new Uint8Array(bytes));await s.close()
      await ExcelFolder.rescan(folder)
      return [...ExcelLinks.rows.values()].find(r=>r.name===name).id
    },{name,bytes})
    await p.waitForFunction(id=>ExcelLinks.rows.get(id)?.checked,id)
    await p.evaluate(id=>ExcelLinks.launch(id,true,true),id)
    await p.waitForSelector('#sh-host:not([hidden]) [data-addr="A1"]')
    return id
  }
  const at=a=>p.locator('[data-addr="'+a+'"]')
  const go=async a=>{
    await p.fill('#sh-address',a)
    await p.press('#sh-address','Enter')
    await at(a).waitFor()
  }
  const read=async id=>{
    const data=await p.evaluate(async id=>Array.from(new Uint8Array(await (await ExcelLinks.read(id)).file.arrayBuffer())),id)
    return X.read(Buffer.from(data),{type:'buffer',cellStyles:true})
  }
  const saved=()=>p.waitForFunction(()=>document.querySelector('#lk-state')?.textContent.includes('PC 저장 완료'))
  p.setDefaultTimeout(22000)
  const id=await open('xlsx',width>600)
  await valid()
  assert.equal(await at('A1').innerText(),'가상 장부')
  assert.equal(await at('B1').count(),0)
  assert.equal(await at('A4').count(),0)
  assert.equal(await at('F1').count(),0)
  await p.click('#sh-hidden')
  assert.equal(await at('A4').count(),1)
  await p.click('#sh-hidden')
  await p.selectOption('#sh-zoom','0.85')
  await go('E3')
  await at('E3').click()
  assert.equal(await p.locator('#sh-edit').isVisible(),false)
  assert.equal(await p.inputValue('#sh-value'),'=SUM(C3:D3)')
  assert.match(await p.innerText('#sh-coach'),/자동 계산/)
  assert.match(await p.innerText('#sh-coach'),/C3:D3/)
  await p.locator('#sh-coach button[data-help]').first().click()
  assert.equal(await p.inputValue('#sh-address'),'C3')
  await go('C3')
  await at('C3').click()
  await p.fill('#sh-edit','1,200')
  await p.press('#sh-edit','Tab')
  assert.equal(await p.inputValue('#sh-address'),'D3')
  await saved()
  assert.equal(await at('C3').textContent(),'1,200')
  assert.equal(await at('E3').textContent(),'1230')
  const wb=await read(id),s=wb.Sheets['원래 순서']
  assert.equal(s.C3.v,1200)
  assert.equal(s.E3.f,'SUM(C3:D3)')
  assert.equal(s.B3.v,'SENSITIVE_PERSON')
  assert.equal(s['!merges'].length,1)
  assert.equal(s['!rows'][3].hidden,true)
  await p.fill('#sh-find','테스트')
  await p.press('#sh-find','Enter')
  await p.waitForFunction(()=>$('sh-address').value==='B5')
  await p.locator('#sh-tabs button').last().click()
  await p.waitForFunction(()=>document.querySelector('[data-addr="A1"]')?.textContent==='두 번째 원본 탭')
  if(width>600){
    await go('E5200')
    await p.waitForFunction(()=>document.querySelector('[data-addr="E5200"]')?.textContent==='5200')
    assert.ok(await p.locator('.sh-cell').count()<2000)
  }
  await valid()
  await p.click('#fs-close')
  await p.waitForSelector('#writer',{state:'hidden'})
  const legacy=await open('xls')
  await go('C3')
  await at('C3').click()
  await p.fill('#sh-edit','112')
  await saved()
  assert.equal((await read(legacy)).Sheets['원래 순서'].C3.v,112)
  await p.click('#fs-close')
  await p.waitForSelector('#writer',{state:'hidden'})
  assert.equal(writes(),0)
  await valid()
  console.log('PASS native XLSX/XLS editor, geometry, tabs, hidden rows, formulas, autosave, privacy',width)
},[1360,390]).catch(e=>{console.error(e.stack.slice(0,1000));process.exitCode=1})
