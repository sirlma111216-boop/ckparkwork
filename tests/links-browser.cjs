// Synthetic Excel forms in an isolated Edge origin-private filesystem. The
// picker, the user's work folders and any remote services are never accessed.
'use strict'
const run=require('./excel-browser.cjs')
const assert=require('node:assert/strict')
const XLSX=require('../public/vendor/xlsx.full.min.js')
const serial=day=>Date.parse(day)/86400000+25569
const today='2026-12-23',tomorrow='2026-12-24'
const name='로컬전용_병원_경리일보(2026.12).xlsx'
const encode=book=>Array.from(new Uint8Array(XLSX.write(book,{type:'array',bookType:'xlsx'})))
function ledger(){
  const s={'!ref':'A1:J36','!merges':[XLSX.utils.decode_range('H1:J1')]}
  for(const [addr,v] of Object.entries({
    H1:'고정 제목',D3:serial('2026-12-22'),E4:'수 입',A5:'현금',D5:100,E5:5,F5:2,
    A6:'하나은행(수입)',D6:200,E6:20,F6:10,
    A20:'하나은행',B20:'외래정산',A21:'하나은행',B21:'간병비',
    B22:'병원비현금수입',B23:'간병비현금수입',B24:'카드수입',
    A29:'지출 내역',D30:'SENSITIVE_PERSON',G30:987654321
  }))s[addr]={t:typeof v==='number'?'n':'s',v}
  for(const [addr,f] of Object.entries({G5:'D5+E5-F5',G6:'D6+E6-F6',G25:'SUM($G$20:$G$24)',G28:'SUM(G26:G27)',G33:'SUM(G30:G32)',G36:'SUM(G34:G35)'}))
    s[addr]={t:'n',f,v:addr==='G5'?103:addr==='G6'?210:0}
  const b=XLSX.utils.book_new()
  XLSX.utils.book_append_sheet(b,s,'12.22')
  return encode(b)
}
run(async({p,writes,valid,tab,file})=>{
  const original=ledger()
  let downloads=0
  p.on('download',()=>downloads++)
  p.setDefaultTimeout(15000)
  const update=async(entries,scan=false)=>p.evaluate(async({entries,scan})=>{
    const parent=await navigator.storage.getDirectory()
    const root=await parent.getDirectoryHandle('회사 업무',{create:true})
    const dir=await root.getDirectoryHandle('병원',{create:true})
    for(const [name,bytes] of entries){
      if(!bytes){await dir.removeEntry(name);continue}
      const h=await dir.getFileHandle(name,{create:true})
      const writer=await h.createWritable()
      await writer.write(new Uint8Array(bytes))
      await writer.close()
    }
    return !scan||await ExcelFolder.rescan(root)
  },{entries,scan})
  const find=async name=>p.waitForFunction(name=>[...ExcelLinks.rows.values()].some(r=>
    r.name===name&&r.checked&&!r.error&&r.hash&&r.handle&&!r.missing),name)
  assert.ok(await update([[name,original],['~$테스트.xlsx',[0]],['메모.txt',[0]]],true))
  await find(name)
  const state=()=>p.evaluate(name=>{
    const {id,k,g,ym,hash,path}=ExcelLinks.docs().find(r=>r.name===name)
    return {id,k,g,ym,hash,path}
  },name)
  const meta=await state(),{id}=meta
  assert.equal(await p.evaluate(()=>ExcelLinks.rows.size),1)
  assert.equal(meta.path,'병원/'+name)
  assert.deepEqual([meta.g,meta.ym,meta.k],[2,'2026-12','ledger'])
  const read=async()=>{
    const bytes=await p.evaluate(async id=>{
      const {file}=await ExcelDisk.snapshot(ExcelLinks.rows.get(id).handle)
      return Array.from(new Uint8Array(await file.arrayBuffer()))
    },id)
    return XLSX.read(Buffer.from(bytes),{type:'buffer'})
  }
  const status=()=>p.evaluate(()=>['fs-progress','lk-state'].map(k=>document.getElementById(k)?.textContent).join(' '))
  const saved=async(sheet,addr,value)=>{
    const until=Date.now()+15000
    let actual
    do{
      const wb=await read()
      actual=wb.Sheets[sheet]?.[addr]?.v
      if(actual===value&&await p.evaluate(async id=>{
        const r=ExcelLinks.rows.get(id)
        return !!r.lastDay&&document.getElementById('lk-state')?.textContent.includes('PC 저장 완료')&&
          r.hash===(await ExcelDisk.snapshot(r.handle)).hash
      },id))return wb
      await p.waitForTimeout(180)
    }while(Date.now()<until)
    assert.fail('Expected '+sheet+'!'+addr+'='+value+', saw '+actual+' · '+await status())
  }
  const ready=()=>p.waitForSelector('.fs-work:not([inert])')
  const open=async day=>{
    await p.evaluate(async([id,day])=>{
      go(day)
      await ExcelLinks.launch(id,true)
    },[id,day])
    await ready()
    await p.click('#sh-tools')
  }
  const close=async()=>{
    await p.click('#fs-close')
    await p.waitForSelector('#writer',{state:'hidden'})
  }
  const funds=async()=>{
    const section=await p.locator('#fs-pick option').evaluateAll(nodes=>nodes.find(n=>n.innerText.includes('계정별 자금'))?.value)
    assert.ok(section,'경리일보 자금 현황')
    await p.selectOption('#fs-pick',section)
    return p.locator('[aria-label="F5"]')
  }
  const edit=async n=>{
    const input=await funds()
    await input.fill(String(n))
    await input.blur()
  }
  const apply=async()=>{
    if(await p.isEnabled('#fs-fill')){
      await p.click('#fs-fill')
      await ready()
    }else await p.click('#fs-save')
  }
  await open(today)
  await apply()
  const first=await saved('12.23','D5',103)
  assert.deepEqual(first.SheetNames,['12.22','12.23'])
  const fresh=first.Sheets['12.23']
  assert.equal(fresh.D3.v,serial(today))
  assert.equal(fresh.G5.f,'D5+E5-F5')
  assert.equal(fresh.D30?.v,undefined)
  assert.equal(fresh.G30?.v,undefined)
  assert.equal(first.Sheets['12.22'].G30.v,987654321)
  await edit(11)
  await saved('12.23','F5',11)
  await edit(31)
  await edit(40)
  const latest=await saved('12.23','F5',40)
  assert.equal(latest.Sheets['12.23'].G5.v,63)
  await close()
  const copies=await p.evaluate(async id=>{
    const items=await ExcelDisk.backups(id)
    const first=items.find(item=>item.original)
    return [items.length,first.hash,Array.from(new Uint8Array(await first.file.arrayBuffer()))]
  },id)
  assert.deepEqual(copies,[2,meta.hash,original])
  await p.reload()
  await p.waitForSelector('body.ready')
  await tab(6)
  await find(name)
  assert.equal((await state()).id,id)
  await open(today)
  assert.equal(await (await funds()).inputValue(),'40')
  await close()
  await open(tomorrow)
  await apply()
  const rolled=await saved('12.24','D5',63)
  assert.deepEqual(rolled.SheetNames,['12.22','12.23','12.24'])
  assert.equal(rolled.Sheets['12.24'].D3.v,serial(tomorrow))
  assert.equal(rolled.Sheets['12.23'].F5.v,40)
  assert.equal(rolled.Sheets['12.24'].F5?.v,undefined)
  console.log('PASS linked folder, autosave, rollover, reopen, original backup')

  const draft=()=>p.evaluate(async id=>{
    const draft=await SheetStore.get(['draft',id,2,'ledger','ledger',selected].join(':'))
    return draft?.changes?.find(([,e])=>e.addr==='F5')?.[1]?.raw
  },id)
  const blocked=async pattern=>{
    await p.waitForFunction(pattern=>new RegExp(pattern).test(['lk-state','fs-progress'].map(k=>document.getElementById(k)?.textContent).join(' ')),pattern)
  }
  await update([['~$'+name,[1]]])
  await edit(17)
  await blocked('사용 중|닫은 뒤|잠금')
  assert.equal((await read()).Sheets['12.24'].F5?.v,undefined)
  assert.equal(await draft(),17)
  await close()
  await update([['~$'+name,null]])
  await open(tomorrow)
  assert.equal(await (await funds()).inputValue(),'17')
  await p.click('#fs-save')
  await saved('12.24','F5',17)
  await edit(18)
  await saved('12.24','F5',18)
  const other=await read()
  other.Sheets['12.24'].E5={t:'n',v:321}
  await update([[name,encode(other)]])
  await edit(29)
  await blocked('변경됐|외부|충돌|다른.*수정')
  const outside=(await read()).Sheets['12.24']
  assert.equal(outside.E5.v,321)
  assert.equal(outside.F5.v,18)
  assert.equal(await draft(),29)
  await close()
  await open(tomorrow)
  assert.equal(await p.locator('#lk-state').count(),0,'An externally changed file should restore a copy-only draft')
  assert.equal(await (await funds()).inputValue(),'29')
  await close()
  assert.equal((await read()).Sheets['12.24'].F5.v,18)
  console.log('PASS locked workbook, retained draft, resume and outside edit conflict')

  const added=file('새로운_매입매출장(2026.12).xlsx',[['매입매출장'],['전표일자','공급가액','부가세','합계'],[today,100,10,110]])
  const prior=(await state()).hash
  other.Sheets['12.24'].E5.v=7654
  assert.ok(await update([[name,encode(other)],[added.name,Array.from(added.buffer)]],true))
  await find(added.name)
  await p.waitForFunction(([id,old])=>{
    const row=ExcelLinks.rows.get(id)
    return row.changed&&row.hash!==old
  },[id,prior])
  await p.fill('#lk-query','새로운')
  assert.match(await p.innerText('#lk-hits'),/새로운_매입매출장/)
  await p.click('#xf-browse')
  await p.fill('#xf-query','병원 경리일보')
  assert.equal(await p.locator('#xf-list .xf-doc').count(),1)
  assert.match(await p.innerText('#xf-list'),/경리일보/)
  await p.click('#xf-close')
  const extra=await p.evaluate(()=>ExcelLinks.docs().find(f=>f.k==='sales').id)
  await p.evaluate(id=>ExcelLinks.details(id),extra)
  await p.click('#lk-pin')
  await p.keyboard.press('Escape')
  await tab(0)
  await p.locator('#xl-live-day button').filter({hasText:'새로운_매입매출장'}).click()
  await ready()
  await p.click('#sh-tools')
  await p.locator('#fs-rows [aria-label="D3"]').fill('110')
  await p.waitForFunction(()=>$('lk-state').innerText.includes('PC 저장 완료'))
  await close()
  const extraData=await p.evaluate(async id=>Array.from(new Uint8Array(await (await ExcelLinks.read(id)).file.arrayBuffer())),extra)
  assert.equal(XLSX.read(Buffer.from(extraData),{type:'buffer'}).Sheets.Sheet1.D3.v,110)
  console.log('PASS pinned file from today, generic cell saved without blur')
  assert.equal(writes(),0)
  assert.equal(downloads,0)
  await valid()
  console.log('PASS scan changes, discover new files, search, zero downloads, zero server writes')
},[1350]).catch(err=>{console.error(err.stack.slice(0,1000));process.exit(1)})
