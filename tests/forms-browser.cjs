// Browser integration with a mock API. All workbooks here are synthetic.
const run=require('./excel-browser.cjs')
const assert=require('node:assert/strict')
const fs=require('node:fs')
const XLSX=require('../public/vendor/xlsx.full.min.js')
const date=d=>Date.parse(d)/86400000+25569
const day='2026-12-23'
const s={'!ref':'A1:J36','!merges':[XLSX.utils.decode_range('H1:J1')]}
for(const [addr,v] of Object.entries({
  H1:'수정하지 않을 제목',D3:date('2026-12-22'),E4:'수 입',A5:'현금',D5:100,E5:5,F5:2,
  A6:'하나은행(수입)',D6:200,E6:20,F6:10,
  A20:'하나은행',B20:'외래정산',A21:'하나은행',B21:'간병비',
  B22:'병원비현금수입',B23:'간병비현금수입',B24:'카드수입',
  A29:'지출 내역',D30:'SENSITIVE_PERSON',G30:987654321
}))s[addr]={t:typeof v==='number'?'n':'s',v}
for(const [addr,f] of Object.entries({G5:'D5+E5-F5',G6:'D6+E6-F6',G25:'SUM($G$20:$G$24)',G28:'SUM(G26:G27)',G33:'SUM(G30:G32)',G36:'SUM(G34:G35)'}))
  s[addr]={t:'n',f,v:addr==='G5'?103:addr==='G6'?210:0}
const b=XLSX.utils.book_new()
XLSX.utils.book_append_sheet(b,s,'12.22')
const ledger={name:'로컬전용_병원_경리일보(2026.12).xlsx',mimeType:'application/octet-stream',buffer:Buffer.from(XLSX.write(b,{type:'array',bookType:'xlsx'}))}
const loaded=async p=>p.waitForSelector('.fs-work:not([inert])')
async function download(p,selector){
  const [dl]=await Promise.all([p.waitForEvent('download'),p.click(selector)])
  const raw=fs.readFileSync(await dl.path())
  await dl.delete()
  return raw
}
run(async({p,file,width,writes,add,valid})=>{
  await p.locator('.fs-choices button').first().waitFor()
  assert.equal(await p.locator('.fs-choices button').count(),10)
  const viewport=async()=>assert.ok(await p.evaluate(()=>$('writer').scrollWidth<=$('writer').clientWidth+1))
  for(let i=0;i<9;i++){
    await p.locator('.fs-choices button').nth(i).click()
    await viewport()
    assert.ok(await p.isDisabled('#fs-start'))
    await p.keyboard.press('Escape')
  }
  const enter=async()=>{
    await p.locator('.fs-choices button').nth(1).click()
    await p.fill('#fs-day',day)
    await p.setInputFiles('#fs-local',ledger)
    await p.waitForSelector('#fs-start:enabled')
    await p.click('#fs-start')
    await loaded(p)
    await p.click('#sh-tools')
    await viewport()
  }
  await enter()
  assert.match(await p.innerText('.fs-tip'),/새 시트/)
  assert.ok(await p.isEnabled('#fs-fill'))
  await p.click('#fs-fill')
  await loaded(p)
  await p.selectOption('#fs-pick','changes')
  await p.fill('#fs-query','D5')
  await p.locator('[data-undo]').first().click()
  await loaded(p)
  await p.selectOption('#fs-pick','suggest')
  await p.fill('#fs-query','D5')
  await p.locator('[data-apply]').first().click()
  await loaded(p)
  const edits=async()=>{
    for(const v of await p.locator('#fs-pick option').evaluateAll(nodes=>nodes.filter(n=>n.innerText.includes('계정별 자금')).map(x=>x.value)))
      await p.selectOption('#fs-pick',v)
    return p.locator('[aria-label="F5"]')
  }
  const input=await edits()
  await input.fill('19,000')
  await p.click('#fs-save')
  await p.waitForFunction(()=>$('fs-progress').textContent.includes('임시 저장됨'))
  await p.click('#fs-close')
  await enter()
  assert.equal(await (await edits()).inputValue(),'19000')
  const out=XLSX.read(await download(p,'#fs-download'),{type:'buffer'})
  assert.equal(out.Sheets['12.22'].G30.v,987654321)
  const sheet=out.Sheets['12.23']
  assert.equal(sheet.D3.v,date(day))
  assert.equal(sheet.F5.v,19000)
  assert.equal(sheet.D5.v,103)
  assert.equal(sheet.G5.f,'D5+E5-F5')
  assert.equal(sheet.D30?.v,undefined)
  assert.equal(sheet.G30?.v,undefined)
  assert.deepEqual(sheet['!merges'],s['!merges'])
  await p.click('#fs-reset')
  await p.waitForFunction(()=>!document.querySelector('.fs-work').inert)
  await p.click('#fs-close')
  const sales=file('로컬전용_병원_매입매출장(2026.12).xlsx',[['매입매출장'],['전표일자','공급가액','부가세','합계'],[day,100,10,111]])
  await p.click('.fs-package')
  await viewport()
  for(const mode of ['vat','withholding','closing']){
    await p.selectOption('#zip-mode',mode)
    assert.equal(await p.inputValue('#zip-from'),{closing:'2026-01',vat:'2026-10',withholding:'2026-12'}[mode])
  }
  await p.setInputFiles('#zip-input',[ledger,sales])
  await p.waitForSelector('#zip-inspect:enabled')
  assert.equal(await p.locator('[data-zip]:checked').count(),2)
  await p.click('#zip-inspect')
  await p.waitForSelector('#zip-result')
  await viewport()
  await p.locator('.fs-ref').filter({hasText:'매입매출장'}).locator('[data-zip]').uncheck()
  assert.ok(await p.isDisabled('#zip-save'))
  await p.click('#zip-inspect')
  await p.waitForSelector('#zip-result')
  const archive=await download(p,'#zip-save')
  const c=XLSX.CFB.read(archive,{type:'buffer'})
  const files=c.FileIndex.filter(item=>item.type===2&&item.size>0&&/\.(xlsx|csv)$/.test(item.name))
  assert.equal(files.length,3)
  assert.deepEqual(Buffer.from(files.find(f=>f.name.endsWith('.xlsx')).content),ledger.buffer)
  assert.ok(files.filter(f=>f.name.endsWith('.csv')).every(f=>!Buffer.from(f.content).toString().includes('로컬전용_병원_매입매출장')))
  await p.click('#zip-close')
  assert.equal(writes(),0)
  await add([ledger])
  await p.locator('.xl-doc').filter({hasText:'경리일보'}).getByText('작성',{exact:true}).click()
  assert.ok(await p.isEnabled('#fs-start'))
  await p.click('#fs-start')
  await loaded(p)
  await p.click('#fs-close')
  await p.click('.fs-package')
  assert.equal(await p.locator('[data-zip]').count(),1)
  assert.equal(await p.locator('[data-zip]:checked').count(),0)
  await p.locator('[data-zip]').check()
  await p.setInputFiles('#zip-input',ledger)
  await p.waitForSelector('#zip-inspect:enabled')
  await p.click('#zip-inspect')
  await p.waitForFunction(()=>$('zip-msg').textContent.includes('중복 파일'))
  assert.ok(await p.isDisabled('#zip-save'))
  await p.click('#zip-close')
  await valid()
  console.log('PASS forms, saved draft, clone, original + selected ZIP, registered file',width)
}).catch(err=>{console.error(err.stack.slice(0,720));process.exit(1)})
