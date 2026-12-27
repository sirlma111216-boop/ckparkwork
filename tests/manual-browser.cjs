'use strict'
// Ephemeral OPFS and a localhost workspace. No native picker or live API.
const run=require('./excel-browser.cjs')
const assert=require('node:assert/strict')
const X=require('../public/vendor/xlsx.full.min.js')
const key='2026-12-01:a'
function fixture(checked=false,ext='xls'){
  const wb=X.utils.book_new()
  const sheet=X.utils.aoa_to_sheet([
    ['2026년 12월 업무'],[],['일','','월','','화','','수','','목','','금','','토'],
    [null,null,null,null,1],[null,null,null,null,checked?'☑':'□','급여 입금 확인'],
    [null,null,null,null,'☑','SENSITIVE_PERSON']
  ])
  sheet.A48={v:'기준일',t:'s'}
  sheet.C49={v:'□',t:'s'}
  sheet['!ref']='A1:N55'
  X.utils.book_append_sheet(wb,sheet,'일정')
  return Array.from(X.write(wb,{type:'buffer',bookType:ext,bookSST:true}))
}
run(async({p,tab,writes,valid,width})=>{
  const ext=width>400?'xls':'xlsx'
  const name='로컬전용_인수인계.'+ext
  const folderName='가상 업무'
  p.setDefaultTimeout(17000)
  const writeFile=(data,connect=false,other='')=>p.evaluate(async({data,connect,name,folderName})=>{
    const folder=await (await navigator.storage.getDirectory()).getDirectoryHandle(folderName,{create:true})
    const handle=await folder.getFileHandle(name,{create:true})
    const stream=await handle.createWritable()
    await stream.write(new Uint8Array(data));await stream.close()
    if(connect)await ExcelFolder.rescan(folder)
  },{name:other||name,data,connect,folderName})
  const read=async()=>p.evaluate(async name=>{
    const row=[...ExcelLinks.rows.values()].find(r=>r.name===name)
    return Array.from(new Uint8Array(await (await row.handle.getFile()).arrayBuffer()))
  },name)
  const status=()=>p.evaluate(()=>document.getElementById('mc-status')?.textContent)
  const waitStatus=async re=>{
    try{await p.waitForFunction(re=>new RegExp(re).test(document.getElementById('mc-status')?.textContent),re)}
    catch{throw Error(re+' / '+await status())}
  }
  const check=async wanted=>{
    const end=Date.now()+15000
    while(Date.now()<end){
      const ws=X.read(Buffer.from(await read()),{type:'buffer'}).Sheets['일정']
      assert.equal(ws.E6.v,'☑')
      assert.equal(ws.C49.v,'□')
      if(ws.E5.v===wanted)return
      await p.waitForTimeout(180)
    }
    throw Error('Expected '+wanted+', status: '+await status())
  }
  await writeFile(fixture(false,ext),true)
  await waitStatus('자동 동기화')
  assert.equal(writes(),0)
  await valid()
  // App -> disk through the editor and the existing cloud save.
  await tab(2)
  const event=p.locator('#month-day-2026-12-01 .month-event:not(.is-prep)').first()
  await event.click()
  for(let i=0;i<4;i++)await p.locator('#steps .step').nth(i).click()
  await p.click('#form button.primary')
  await check('☑')
  await tab(6)
  await waitStatus('자동 동기화')
  assert.equal(writes(),1)
  // A saved Excel change after reload, with no manual refresh or registration.
  await p.reload()
  await p.waitForSelector('body.ready')
  await tab(6)
  await waitStatus('자동 동기화')
  const progress=n=>p.waitForFunction(({key,n})=>db.progress[key]===n&&document.querySelector('#syncStatus').dataset.state==='ok',{key,n})
  await writeFile(fixture(false,ext))
  await progress(0)
  await writeFile(fixture(true,ext))
  await progress(4)
  assert.equal(writes(),3)
  assert.deepEqual(await p.evaluate(key=>db.completedOn[key],key),[null,null,null,null])
  await check('☑')
  // Excel lock pauses a write. Releasing it permits automatic retry.
  const lock=on=>p.evaluate(async({name,folderName,on})=>{
    const dir=await (await navigator.storage.getDirectory()).getDirectoryHandle(folderName)
    if(on)await dir.getFileHandle('~$'+name,{create:true})
    else await dir.removeEntry('~$'+name)
  },{name,folderName,on})
  await lock(true)
  await p.evaluate(k=>{stepProgress(k,0);save()},key)
  await waitStatus('저장하고 닫으면')
  await check('☑')
  await lock(false)
  await check('□')
  await waitStatus('자동 동기화')
  assert.equal(writes(),4)
  assert.ok(await p.evaluate(async()=>!!(await ExcelDisk.backups(ExcelLinks.docs()[0].id)).find(x=>x.original)))
  await valid()
  console.log('PASS',ext,'app edit, Excel undo/redo, persisted baseline, lock/retry, private and no echo')
  // Contradictory progress edits need a deliberate choice.
  await writeFile(fixture(true,ext))
  await p.evaluate(k=>{stepProgress(k,2);save()},key)
  await waitStatus('양쪽에서')
  assert.equal(await p.evaluate(k=>db.progress[k],key),2)
  // Simulate a brief overlap with a folder scan. A click must not be lost.
  await p.evaluate(()=>{window.excelBusy=true})
  await p.locator('.mc-conflict button').last().click()
  await p.evaluate(()=>{window.excelBusy=false})
  await progress(4)
  await waitStatus('자동 동기화')
  await writeFile(fixture(false,ext))
  await p.click('#mc-now')
  await progress(2)
  await waitStatus('자동 동기화')
  await p.selectOption('#mc-file','off')
  await waitStatus('일시 중지')
  await writeFile(fixture(true,ext))
  await p.evaluate(()=>ManualSync.now())
  assert.equal(await p.evaluate(k=>db.progress[k],key),2)
  await valid()
  console.log('PASS',ext,'conflict choice, restore partial approval, pause')
  // With several handover files, do not guess which one should receive edits.
  const other='로컬전용_인수인계_사본.'+ext
  await writeFile(fixture(false,ext),true,other)
  await p.waitForFunction(()=>document.querySelectorAll('#mc-file option').length===4)
  await p.focus('#mc-file')
  await p.selectOption('#mc-file','')
  await waitStatus('선택하세요')
  await p.evaluate(()=>ManualSync.now())
  assert.equal(await p.evaluate(k=>db.progress[k],key),2)
  const selected=await p.evaluate(name=>[...ExcelLinks.rows.values()].find(r=>r.name===name).id,other)
  await p.focus('#mc-file')
  await p.selectOption('#mc-file',selected)
  await waitStatus('자동 동기화')
  assert.equal(await p.evaluate(k=>db.progress[k],key),2)
  await writeFile(fixture(true,ext),false,other)
  await p.click('#mc-now')
  await progress(4)
  await waitStatus('자동 동기화')
  await valid()
  console.log('PASS',ext,'multiple files and specific workbook selection')
},[1350,390]).catch(e=>{console.error(e.stack.slice(0,800));process.exitCode=1})
