// Run with Node, Playwright and Edge. Only an empty origin-private directory
// handle is persisted. Its descendants and the dropped files are synthetic.
const assert=require('node:assert/strict')
const run=require('./excel-browser.cjs')
const total=4007
function installTree(){
  const name='가상 전체 업무',stamp=1797990000000
  const metrics=window.treeMetrics={scans:0,walks:0,drop:{}}
  const pad=(n,digits)=>String(n).padStart(digits,'0')
  const file=(name,i)=>({name,kind:'file',getFile:async()=>new File([String(i)],name,{lastModified:stamp+i})})
  const directory=(name,children)=>({
    kind:'directory',name,
    async *entries(){for(const h of children)yield [h.name,h]}
  })
  const groups=[]
  for(let group=1;group<=20;group++){
    const files=[]
    for(let i=1;i<=200;i++){
      const extension=['xlsx','xlsm','xls'][i%3]
      files.push(file('자료'+pad(i,3)+'.'+extension,200*(group-1)+i))
    }
    groups.push(directory('사업장'+pad(group,2),[directory('2026년',[directory('12월',files)])]))
  }
  const tail=Array.from({length:7},(_,i)=>file('마지막검증-'+pad(i+1,2)+'.xlsx',4001+i))
  groups.push(directory('별도보관',[directory('하위폴더',[directory('깊은폴더',tail)])]))
  groups.push(file('~$열린파일.xlsx',9998),file('메모.txt',9999))
  // Use a native root so storing and retrieving its handle through IndexedDB
  // takes the same path as a real folder. No workbook is ever created on disk.
  const entries=FileSystemDirectoryHandle.prototype.entries
  FileSystemDirectoryHandle.prototype.entries=function(){
    if(this.name!==name)return entries.call(this)
    metrics.walks++
    return directory(name,groups).entries()
  }
  window.showDirectoryPicker=async()=>{
    sessionStorage.pickerCalls=String(Number(sessionStorage.pickerCalls||0)+1)
    return (await navigator.storage.getDirectory()).getDirectoryHandle(name,{create:true})
  }
  // Bypass only Excel parsing. The real folder walker, index batches, UI,
  // filtering, worker-pool scheduling and reload behavior remain in use.
  const NativeWorker=window.Worker
  window.Worker=class{
    constructor(url,options){
      if(new URL(url,location.href).pathname!=='/excel-worker.js')return new NativeWorker(url,options)
    }
    terminate(){this.closed=true}
    postMessage(job){
      if(job.action!=='scan')throw Error('unexpected worker action')
      metrics.scans++
      const data={kind:'expense',g:2,ym:'2026-12',confidence:'high',sheets:1,warnings:[],
        hash:(job.file.lastModified-stamp).toString(16).padStart(64,'0')}
      queueMicrotask(()=>{if(!this.closed)this.onmessage({data:{data}})})
    }
  }
}
run(async({p,tab,valid,writes})=>{
  p.setDefaultTimeout(70000)
  await p.addInitScript(installTree)
  async function reload(){
    await p.reload()
    await p.waitForSelector('body.ready')
    await tab(6)
  }
  async function verifyIndex(reconnected){
    await p.waitForFunction(()=>window.treeMetrics.walks>0&&ExcelLinks.notice.includes('사용 가능')&&document.querySelector('#xf-browse:enabled'))
    const actual=await p.evaluate(again=>{
      const docs=ExcelLinks.docs()
      const ids=new Map(docs.map(r=>[r.path,r.id]))
      const saved=JSON.stringify([...ids].sort(([a],[b])=>a<b?-1:a>b?1:0))
      if(!again)sessionStorage.pathIds=saved
      const expected=[]
      for(let i=1;i<=20;i++)for(let j=1;j<=200;j++){
        expected.push('사업장'+String(i).padStart(2,'0')+'/2026년/12월/자료'+String(j).padStart(3,'0')+'.'+['xlsx','xlsm','xls'][j%3])
      }
      for(let i=1;i<=7;i++)expected.push('별도보관/하위폴더/깊은폴더/마지막검증-0'+i+'.xlsx')
      return {
        rows:ExcelLinks.rows.size,docs:docs.length,paths:ids.size,unique:new Set(ids.values()).size,
        missing:expected.filter(path=>!ids.has(path)).length,checked:[...ExcelLinks.rows.values()].filter(r=>r.checked&&!r.error).length,
        sameName:docs.filter(r=>r.name==='자료200.xls').length,
        stable:sessionStorage.pathIds===saved,picks:Number(sessionStorage.pickerCalls)
      }
    },reconnected)
    assert.deepEqual(actual,{rows:total,docs:total,paths:total,unique:total,missing:0,checked:total,sameName:20,stable:true,picks:1})
    assert.match((await p.innerText('#xf-status')).replace(/,/g,''),/4007개 등록/)
    await p.click('#xf-browse')
    assert.match((await p.innerText('#xf-count')).replace(/,/g,''),/4007개 \/ 전체 4007개/)
    const query=p.locator('#xf-query'),list=p.locator('#xf-list .xf-doc')
    assert.equal(await list.count(),35)
    for(let n=0;n<3;n++)await p.click('#xf-next')
    assert.match(await p.innerText('#xf-page'),/^4 \/ 115쪽/)
    assert.equal(await list.count(),35)
    await query.fill('자료200.xls')
    assert.equal(await list.count(),20)
    await query.fill('사업장20 자료200.xls')
    assert.equal(await list.count(),1)
    assert.match(await list.innerText(),/사업장20\/2026년\/12월/)
    await query.fill('깊은폴더 마지막검증-07')
    assert.equal(await list.count(),1)
    assert.match(await list.innerText(),/마지막검증-07\.xlsx/)
    await p.click('#xf-close')
    await valid()
  }
  await reload()
  await p.click('#xf-open')
  await verifyIndex(false)
  assert.equal(await p.evaluate(()=>treeMetrics.scans),total)
  await reload()
  await verifyIndex(true)
  // Simulate an older WebKit drop. Each directory must be drained until the
  // final empty batch, including when a child appears after the 200th item.
  await p.evaluate(()=>{
    const part=(start,count)=>Array.from({length:count},(_,offset)=>{
      const i=start+offset,name='드롭장부-'+i+'.xlsx'
      return {isFile:true,isDirectory:false,name,file(ok){
        queueMicrotask(()=>ok(new File([String(i)],name,{lastModified:1797990000000+5000+i})))
      }}
    })
    function folder(name,items){
      return {isDirectory:true,isFile:false,name,createReader(){
        const calls=treeMetrics.drop[name]=[]
        let at=0
        return {readEntries(ok){
          const chunk=items.slice(at,at+100)
          at+=chunk.length
          calls.push(chunk.length)
          queueMicrotask(()=>ok(chunk))
        }}
      }}
    }
    const root=folder('root',[...part(1,205),folder('child',part(206,102))])
    const event=new Event('drop',{cancelable:true,bubbles:true})
    Object.defineProperty(event,'dataTransfer',{value:{files:[],items:[{kind:'file',webkitGetAsEntry:()=>root}]}})
    document.querySelector('#xl-drop').dispatchEvent(event)
  })
  await p.waitForSelector('#xl-preview',{state:'attached'})
  assert.deepEqual(await p.evaluate(()=>treeMetrics.drop),{root:[100,100,6,0],child:[100,2,0]})
  assert.equal(await p.evaluate(()=>ExcelInbox.pending),307)
  assert.match(await p.textContent('#xl-preview .xl-action'),/새 자료 307개/)
  const names=await p.evaluate(()=>{
    const names=[]
    for(let pg=0;pg<Math.ceil(ExcelInbox.pending/25);pg++){
      if(pg)ExcelInbox.movePage(1)
      for(const node of document.querySelectorAll('#xl-preview .xl-stage strong'))names.push(node.textContent)
    }
    ExcelInbox.discard()
    return names
  })
  assert.deepEqual(names,Array.from({length:307},(_,i)=>'드롭장부-'+(i+1)+'.xlsx'))
  assert.equal(writes(),0)
  await valid()
  console.log('PASS 4,007 paths, same names, late-page search and remembered folder. WebKit drop 307/307 including nested batches.')
},[1350]).catch(err=>{console.error(err.stack.slice(0,850));process.exit(1)})
