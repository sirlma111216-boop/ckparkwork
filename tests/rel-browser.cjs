// All files are synthetic, private to this browser context and read back from OPFS.
'use strict'
const assert=require('node:assert/strict')
const run=require('./excel-browser.cjs')
const X=require('../public/vendor/xlsx.full.min.js')
const day='2026-12-29'
const sheet='정산'
const names=['병원 법인카드(2026.12).xlsx','병원 지출결의(2026.12).xlsx','병원 지출결의(2026.11).xlsx','상가 지출결의(2026.12).xlsx']
run(async({p,file,valid,writes,tab,width})=>{
  p.setDefaultTimeout(25000)
  let downloads=0
  p.on('download',()=>downloads++)
  const data=names.map(name=>Array.from(file(name,[
    ['전표번호','거래일자','거래처명','금액','메모'],
    ['EX-1',day,'예시상점',15000,'SENSITIVE_PERSON'],
    ['EX-2',day,'예시상점',15000,'유지']
  ],sheet).buffer))
  assert.ok(await p.evaluate(async({data,names})=>{
    const root=await (await navigator.storage.getDirectory()).getDirectoryHandle('연결 테스트',{create:true})
    for(const [i,name] of names.entries()){
      const h=await root.getFileHandle(name,{create:true}),w=await h.createWritable()
      await w.write(new Uint8Array(data[i]))
      await w.close()
    }
    return ExcelFolder.rescan(root)
  },{data,names}))
  async function open(){
    await p.waitForFunction(()=>[...ExcelLinks.rows.values()].filter(r=>r.checked&&r.handle&&r.hash&&!r.error).length===4)
    const docs=await p.evaluate(names=>names.map(name=>{
      const {id,k,g,ym,relations}=ExcelLinks.docs().find(d=>d.name===name)
      return {id,k,g,ym,relations}
    }),names)
    assert.deepEqual(docs.map(d=>[d.k,d.g,d.ym]),[['card',2,'2026-12'],['expense',2,'2026-12'],['expense',2,'2026-11'],['expense',1,'2026-12']])
    await p.evaluate(async([id,day])=>{go(day);await ExcelLinks.launch(id,true,true,day)},[docs[0].id,day])
    await p.waitForSelector('.fs-work:not([inert])')
    await p.waitForSelector('#rel-open')
    return docs[1].id
  }
  async function snapshot(){
    const bytes=await p.evaluate(names=>Promise.all(names.map(async name=>{
      const row=[...ExcelLinks.rows.values()].find(r=>r.name===name)
      return Array.from(new Uint8Array(await (await row.handle.getFile()).arrayBuffer()))
    })),names)
    assert.deepEqual(bytes.slice(2),data.slice(2),'different month or business was touched')
    return bytes.slice(0,2).map(b=>{
      const s=X.read(Buffer.from(b),{type:'buffer'}).Sheets[sheet]
      assert.equal(s.D3.v,15000)
      assert.equal(s.E2.v,'SENSITIVE_PERSON')
      return s.D2?.v
    })
  }
  async function change(amount,target=amount){
    await p.click('[data-addr="D2"]')
    await p.fill('#sh-edit',String(amount))
    await p.press('#sh-edit','Enter')
    await p.waitForFunction(()=>/^PC 저장 완료/.test(document.querySelector('#lk-state')?.textContent)&&
      !/대조 중/.test(document.querySelector('#lk-state').textContent)&&!/확인 중/.test(document.querySelector('#rel-open').textContent))
    assert.deepEqual(await snapshot(),[amount,target],await p.innerText('#rel-open'))
  }
  const id=await open()
  async function audit(){
    return p.evaluate(async day=>(await DayRelations.audit(day,[],()=>{},()=>false))
      .map(b=>({id:b.src?.id,issues:b.issues,notes:b.notes})),day)
  }
  assert.deepEqual(await snapshot(),[15000,15000])
  await change(18500)
  const saved=await audit()
  assert.equal(saved.length,2)
  assert.ok(saved.every(r=>!r.issues.length&&r.notes.includes('저장한 연동값 1칸 일치')))
  await p.click('#rel-open')
  assert.match(await p.innerText('#rel-detail'),/1칸 반영/)
  assert.match(await p.innerText('#rel-detail'),/정산!D2/)
  assert.ok(await p.evaluate(()=>{const d=document.querySelector('#rel-detail');return d.scrollWidth<=d.clientWidth+1}),'detail overflow')
  await p.click('#rel-close')
  await change(19200)
  await change(15000)
  await p.click('#fs-close')
  await p.waitForSelector('#writer',{state:'hidden'})
  await p.reload()
  await p.waitForSelector('body.ready')
  await tab(6)
  assert.equal(await open(),id)
  await change(21300)
  const lock=on=>p.evaluate(async([id,on])=>{
    const {name,dir}=ExcelLinks.rows.get(id)
    if(on)await dir.getFileHandle('~$'+name,{create:true})
    else await dir.removeEntry('~$'+name)
  },[id,on])
  await lock(true)
  await change(22200,21300)
  await change(22400,21300)
  await lock(false)
  await p.click('#rel-open')
  await p.click('#rel-retry')
  await p.waitForFunction(()=>document.querySelector('#rel-detail').textContent.includes('1칸 반영'))
  assert.deepEqual(await snapshot(),[22400,22400])
  await p.click('#rel-close')
  await p.evaluate(async id=>{
    const r=await ExcelLinks.read(id)
    const blob=await FormExport.create(r.file,{sheet:'정산',edits:[{sheet:'정산',addr:'D2',raw:34500}]})
    const w=await r.handle.createWritable()
    await w.write(blob)
    await w.close()
  },id)
  const mismatch=(await audit()).find(r=>r.id===id)
  assert.match(mismatch.issues.join(' '),/다른 칸 1개 · D2/)
  await change(23600,34500)
  await p.click('#rel-open')
  assert.match(await p.innerText('#rel-detail'),/반영 보류/)
  await p.click('#rel-close')
  await p.click('#fs-close')
  assert.equal(downloads,0)
  assert.equal(writes(),0)
  await valid()
  console.log('PASS',width,'automatic linked table, repeat, revert, reload, file lock, retry, manual conflict, no downloads or API writes')
},[1350,390]).catch(e=>{console.error(e.stack.slice(0,1000));process.exitCode=1})
