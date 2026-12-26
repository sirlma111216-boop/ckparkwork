// Use synthetic files in an isolated browser storage directory. Only the
// password error response is mocked. All other cases use the real reader.
const assert=require('node:assert/strict')
const run=require('./excel-browser.cjs')
run(async({p,file,writes,valid,width,tab})=>{
  await p.addInitScript(()=>{
    const WorkerClass=window.Worker
    window.Worker=class extends WorkerClass{
      postMessage(job,...rest){
        if(job.file?.name?.startsWith('잠김')){
          queueMicrotask(()=>this.onmessage({data:{error:'열기 암호가 있습니다.',code:'password'}}))
          return
        }
        super.postMessage(job,...rest)
      }
    }
  })
  await p.reload()
  await p.waitForSelector('body.ready')
  await tab(6)
  const sample=Array.from(file('정상.xlsx',[['현금수입'],[30]]).buffer)
  await p.evaluate(async data=>{
    const root=await (await navigator.storage.getDirectory()).getDirectoryHandle('검증',{create:true})
    for(const [name,bytes] of [['정상.xlsx',new Uint8Array(data)],['잠김.xls','mock'],['잠김.xlsx','mock'],
      ['웹.xls','<html><table><tr><td>1</td></tr></table></html>'],['잘못된 형식.xls','broken']]){
      const handle=await root.getFileHandle(name,{create:true})
      const w=await handle.createWritable()
      await w.write(bytes)
      await w.close()
    }
    await ExcelFolder.rescan(root)
  },sample)
  await p.waitForFunction(()=>ExcelLinks.notice.includes('사용 가능 1개'))
  const counts=()=>p.evaluate(()=>ExcelLinks.problems().map(x=>[x.code,x.count]).sort())
  assert.deepEqual(await counts(),[['format',1],['html',1],['password',2]])
  await valid()
  await p.click('#xf-show-issues')
  await p.waitForSelector('#xf-list .xf-limited')
  assert.equal(await p.locator('#xf-list .xf-limited').count(),4)
  await p.selectOption('#xf-issue','html')
  assert.equal(await p.locator('#xf-list .xf-limited').count(),1)
  assert.match(await p.innerText('#xf-list'),/웹 표/)
  await p.click('#xf-list [data-xf]')
  await p.waitForSelector('#lk-issues-back')
  assert.equal(await p.locator('#lk-edit').count(),0)
  await p.click('#lk-issues-back')
  assert.equal(await p.inputValue('#xf-issue'),'html')
  await p.click('#xf-close')
  await p.click('[data-issue="password"]')
  assert.equal(await p.inputValue('#xf-issue'),'password')
  assert.equal(await p.locator('#xf-list .xf-limited').count(),2)
  assert.match(await p.innerText('#xf-list'),/암호/)
  await p.fill('#xf-query','.xlsx')
  assert.equal(await p.locator('#xf-list .xf-limited').count(),1)
  await p.click('#xf-close')
  await p.evaluate(async data=>{
    const r=[...ExcelLinks.rows.values()].find(x=>x.problemCode==='format')
    const w=await r.handle.createWritable()
    await w.write(new Uint8Array(data))
    await w.close()
  },sample)
  await p.click('#xf-retry')
  await p.waitForFunction(()=>ExcelLinks.notice.includes('사용 가능 2개'))
  assert.deepEqual(await counts(),[['html',1],['password',2]])
  await valid()
  assert.equal(writes(),0)
  console.log('PASS reason counts, filters, safe file information and local retry',width)
},[1350,390,320]).catch(e=>{console.error(e.stack.slice(0,900));process.exitCode=1})
