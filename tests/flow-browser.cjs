// Three synthetic workbooks in an isolated, disposable browser filesystem.
// No native picker, user directories, public API or downloads are involved.
'use strict'
const assert=require('node:assert/strict')
const run=require('./excel-browser.cjs')
const XLSX=require('../public/vendor/xlsx.full.min.js')
const day='2026-12-23',stamp=Date.parse(day)/86400000+25569
const date='12.23',income='수입(2026.12)',expense='지출(2026.12)'
const fileNames={ledger:'병원 경리일보(2026.12).xlsx',report:'병원 총무과 일일보고서(2026.12).xlsx',monthly:'병원 수입지출내역(2026.12).xlsx'}
const formula=(f,v=0)=>({t:'n',f,v})
function book(defs){
  const wb=XLSX.utils.book_new()
  for(const [name,range,cells] of defs){
    const ws={'!ref':range}
    for(const [key,value] of Object.entries(cells)){
      ws[key]=typeof value==='object'?value:{t:typeof value==='number'?'n':'s',v:value}
    }
    XLSX.utils.book_append_sheet(wb,ws,name)
  }
  return Array.from(new Uint8Array(XLSX.write(wb,{type:'array',bookType:'xlsx'})))
}
const ledger=book([[date,'A1:J36',{
  D3:stamp,E4:'수 입',A5:'현금',D5:100,G5:formula('D5+E5-F5',100),
  A6:'하나은행(수입)',D6:200,E6:201,F6:85,G6:formula('D6+E6-F6',316),
  A20:'하나은행',B20:'외래정산',A21:'하나은행',B21:'간병비',
  B22:'병원비현금수입',B23:'간병비현금수입',B24:'카드수입',
  G25:formula('SUM(G20:G24)'),G28:formula('SUM(G26:G27)'),
  A29:'지출 내역',A30:'하나은행',B30:'소모품',D30:'가상거래처',E30:'테스트 종이',
  G33:formula('SUM(G30:G32)'),G36:formula('SUM(G34:G35)')
}]])
const report=book([[date,'A1:F42',{
  B2:'총무과 일일 보고서',E5:stamp,C18:'병원비 계좌수입',C19:'병원비 현금수입',C20:'카드수입',
  C21:'간병비',C22:'기타수입',D23:formula('SUM(D18:D22)'),D28:formula('SUM(D25:D27)'),E36:formula('SUM(E33:E35)')
}]])
const monthly=book([
  [income,'A1:Q13',{
    A1:'병원 수입내역',A2:'2026.12',A5:'입금일',J6:'양방',J7:'내역',K7:'금액',M6:'카드',N5:'간병비',
    A8:stamp,A10:stamp+1,Q8:formula('K8+K9+M8+N8')
  }],
  [expense,'A1:G10',{
    A1:'병원 지출내역',A2:'2026.12',A4:'번호',B4:'지출일',C4:'거래처',D4:'내역',E4:'금액',F4:'계정과목',
    A5:1,B5:stamp-1,C5:'기존 거래처',E5:99,A6:2,A7:3,A8:4,A9:'합계',E9:formula('SUM(E5:E8)',99)
  }]
])
run(async({p,writes,valid,tab})=>{
  let downloads=0
  p.setDefaultTimeout(20000)
  p.on('download',()=>downloads++)
  assert.ok(await p.evaluate(async({data,names})=>{
    const root=await (await navigator.storage.getDirectory()).getDirectoryHandle('월간 업무',{create:true})
    const dir=await root.getDirectoryHandle('병원',{create:true})
    for(const [kind,bytes] of Object.entries(data)){
      const h=await dir.getFileHandle(names[kind],{create:true}),writer=await h.createWritable()
      await writer.write(new Uint8Array(bytes))
      await writer.close()
    }
    return ExcelFolder.rescan(root)
  },{data:{ledger,report,monthly},names:fileNames}))
  const ready=()=>p.waitForFunction(()=>[...ExcelLinks.rows.values()].filter(r=>r.checked&&r.handle&&r.hash&&!r.error).length===3)
  await ready()
  const index=await p.evaluate(()=>Object.fromEntries(ExcelLinks.docs().map(r=>[r.k,{id:r.id,g:r.g,ym:r.ym}])))
  for(const k of ['ledger','monthly','report']){
    assert.equal(index[k]?.g,2,k+' site')
    assert.equal(index[k].ym,'2026-12',k+' period')
  }
  const open=async()=>{
    await p.evaluate(async([id,day])=>{go(day);await ExcelLinks.launch(id,true)},[index.ledger.id,day])
    await p.waitForSelector('.fs-work:not([inert])')
    await p.click('#sh-tools')
    await p.waitForSelector('#flow-panel')
  }
  const close=async()=>{
    await p.click('#fs-close')
    await p.waitForSelector('#writer',{state:'hidden'})
  }
  const change=async(label,addr,n)=>{
    const value=await p.locator('#fs-pick option').evaluateAll((options,label)=>options.find(option=>option.textContent.includes(label))?.value,label)
    assert.ok(value,label)
    await p.selectOption('#fs-pick',value)
    const field=p.locator('#fs-rows [aria-label="'+addr+'"]')
    await field.fill(String(n))
    await field.blur()
  }
  const snapshot=async()=>{
    const data=await p.evaluate(async index=>{
      const entries=[]
      for(const [kind,meta] of Object.entries(index)){
        const f=await ExcelLinks.rows.get(meta.id).handle.getFile()
        entries.push([kind,Array.from(new Uint8Array(await f.arrayBuffer()))])
      }
      return entries
    },index)
    const docs=Object.fromEntries(data.map(([kind,bytes])=>[kind,XLSX.read(Buffer.from(bytes),{type:'buffer'}).Sheets]))
    return {src:docs.ledger[date],r:docs.report[date],s:docs.monthly[income],e:docs.monthly[expense]}
  }
  const status=()=>p.evaluate(()=>['lk-state','flow-state'].map(k=>document.getElementById(k)?.textContent).join(' · '))
  const check=async(bank,out)=>{
    let values
    const until=Date.now()+20000
    do{
      // A live File snapshot is invalidated while a swap file is published.
      // Read the committed generation on the next poll instead.
      const data=await snapshot().catch(err=>{
        if(!String(err).includes('NotReadableError'))throw err
      })
      if(!data){await p.waitForTimeout(150);continue}
      const {src,r,s,e}=data
      values=[src.G20?.v,r.D18?.v,s.K9?.v,src.G30?.v,r.D25?.v,e.E6?.v]
      if(values.every((v,i)=>v===(i<3?bank:out))&&(await status()).includes('PC 저장 완료')){
        assert.equal(r.D26?.v,undefined,'duplicate report expense')
        assert.equal(e.E7?.v,undefined,'duplicate monthly expense')
        assert.equal(e.E5?.v,99,'pre-existing manual expense')
        assert.equal(e.E9?.f,'SUM(E5:E8)')
        assert.equal(r.D28?.f,'SUM(D25:D27)')
        if(out!==undefined){
          assert.equal(e.B6?.v,stamp)
          assert.equal(e.C6?.v,'가상거래처')
          assert.equal(e.D6?.v,'테스트 종이')
          assert.equal(e.F6?.v,'소모품')
        }
        return
      }
      await p.waitForTimeout(230)
    }while(Date.now()<until)
    assert.fail('Expected '+bank+' / '+out+' but got '+values.join(',')+' · '+await status())
  }
  await open()
  await p.click('#sh-native')
  await p.click('[data-addr="G20"]')
  await p.fill('#sh-edit','201')
  await p.press('#sh-edit','Enter')
  await check(201,undefined)
  await p.click('[data-addr="G30"]')
  await p.fill('#sh-edit','85')
  await p.press('#sh-edit','Enter')
  await check(201,85)
  await p.click('#sh-tools')
  await change('수입 명세','G20',209)
  await check(209,85)
  await close()
  await p.reload()
  await p.waitForSelector('body.ready')
  await tab(6)
  await ready()
  await open()
  await change('지출 명세','G30',92)
  await check(209,92)
  if(await p.locator('#flow-retry:enabled').count()){
    await p.click('#flow-retry')
    await p.waitForTimeout(700)
    await check(209,92)
  }
  // Removing the last detail must not resurrect a stale top-level total.
  await change('지출 명세','G30','')
  await check(209,undefined)
  await change('지출 명세','G30',92)
  await check(209,92)
  await change('수입 명세','G20','')
  await check(undefined,92)
  await change('수입 명세','G20',209)
  await check(209,92)
  const lock=on=>p.evaluate(async({id,on})=>{
    const {dir,name}=ExcelLinks.rows.get(id)
    if(on)await dir.getFileHandle('~$'+name,{create:true})
    else await dir.removeEntry('~$'+name)
  },{id:index.report.id,on})
  await lock(true)
  await change('지출 명세','G30',97)
  const heldBack=()=>p.waitForFunction(()=>document.querySelector('#flow-state').textContent.includes('반영 보류')&&document.querySelector('#lk-state').textContent.includes('PC 저장 완료'))
  await heldBack()
  const held=await snapshot()
  assert.equal(held.src.G30.v,97)
  assert.equal(held.r.D25.v,92)
  assert.equal(held.e.E6.v,97)
  await lock(false)
  await p.click('#flow-retry')
  await check(209,97)
  await p.waitForSelector('#flow-retry:enabled')
  await p.click('#fs-reset')
  await p.waitForSelector('#fs-start')
  const reset=await snapshot()
  assert.equal(reset.src.G30.v,85)
  assert.equal(reset.r.D25.v,85)
  assert.equal(reset.e.E6.v,85)
  await p.click('#writer .fs-top button')
  await p.waitForSelector('#writer',{state:'hidden'})
  console.log('PASS last-row clearing, locked target isolation, retry and session rollback')
  // A manual edit to the report stops writes to that report only.
  await p.evaluate(async id=>{
    const r=await ExcelLinks.read(id)
    const blob=await FormExport.create(r.file,{sheet:'12.23',edits:[{sheet:'12.23',addr:'D25',raw:1234}]})
    const writer=await r.handle.createWritable()
    await writer.write(blob)
    await writer.close()
  },index.report.id)
  await open()
  await change('지출 명세','G30',105)
  await heldBack()
  const manual=await snapshot()
  assert.equal(manual.src.G30.v,105)
  assert.equal(manual.r.D25.v,1234)
  assert.equal(manual.r.D26?.v,undefined)
  assert.equal(manual.e.E6.v,105)
  await close()
  console.log('PASS external correction protected with other target still synchronized')
  // Two same-month reports, no monthly workbook and one report from a
  // different period. Never guess a destination or backfill untouched expenses.
  const prior=book([['12.22','A1:F42',{
    B2:'총무과 일일 보고서',E5:stamp-1,C18:'병원비 계좌수입',C19:'병원비 현금수입',C20:'카드수입',D18:555,
    C21:'간병비',C22:'기타수입',D23:formula('SUM(D18:D22)'),D28:formula('SUM(D25:D27)'),
    C25:'전일',D25:333,E36:formula('SUM(E33:E35)')
  }]])
  const past=XLSX.read(Buffer.from(ledger),{type:'buffer'})
  past.Sheets[date].G30={t:'n',v:85}
  const second=Array.from(XLSX.write(past,{type:'buffer',bookType:'xlsx'}))
  await p.evaluate(async({second,prior,names})=>{
    const root=await (await navigator.storage.getDirectory()).getDirectoryHandle('두번째 업무',{create:true})
    for(const [name,data] of [[names.ledger,second],[names.report,prior],['사본'+names.report,prior],[names.report.replace('2026.12','2026.11'),prior]]){
      const file=await root.getFileHandle(name,{create:true}),writer=await file.createWritable()
      await writer.write(new Uint8Array(data))
      await writer.close()
    }
    await ExcelFolder.rescan(root)
  },{second,prior,names:fileNames})
  await p.waitForFunction(()=>[...ExcelLinks.rows.values()].filter(r=>r.checked&&r.handle&&!r.error).length===4)
  const docs=await p.evaluate(()=>ExcelLinks.docs())
  index.ledger=docs.find(d=>d.k==='ledger')
  const wanted=docs.find(d=>d.name===fileNames.report)
  await open()
  await change('수입 명세','G20',300)
  await p.waitForFunction(()=>document.getElementById('lk-state').textContent.includes('PC 저장 완료'))
  assert.match(await status(),/2개 중 선택 필요/)
  assert.match(await status(),/해당 월 파일 없음/)
  const readReports=async()=>p.evaluate(async()=>Promise.all([...ExcelLinks.rows.values()].filter(r=>r.k==='report').map(async r=>[r.id,Array.from(new Uint8Array(await (await r.handle.getFile()).arrayBuffer()))])))
  for(const [,bytes] of await readReports())assert.deepEqual(bytes,prior)
  await p.click('#flow-panel summary')
  await p.selectOption('#flow-panel [data-flow=report]',wanted.id)
  await p.click('#flow-retry')
  await p.waitForFunction(()=>document.querySelector('#flow-state').textContent.includes('칸 반영'))
  for(const [id,bytes] of await readReports()){
    if(id!==wanted.id){assert.deepEqual(bytes,prior);continue}
    const sheets=XLSX.read(Buffer.from(bytes),{type:'buffer'}).Sheets
    assert.equal(sheets['12.22'].D18.v,555)
    assert.equal(sheets['12.22'].D25.v,333)
    assert.equal(sheets[date].D18.v,300)
    assert.equal(sheets[date].E5.v,stamp)
    assert.equal(sheets[date].D25?.v,undefined)
  }
  await p.setViewportSize({width:390,height:850})
  assert.ok(await p.evaluate(()=>{const el=document.getElementById('flow-panel');return el.scrollWidth<=el.clientWidth+1}))
  await close()
  console.log('PASS missing/ambiguous and different period, manual choice, new report tab, no stale transactions, mobile fit')
  assert.equal(downloads,0)
  assert.equal(writes(),0)
  await valid()
  console.log('PASS ledger edit to report and monthly expense, reload, no duplicates, no downloads or API writes')
},[1350]).catch(e=>{console.error(e.stack.slice(0,950));process.exitCode=1})
