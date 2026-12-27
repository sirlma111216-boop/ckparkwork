'use strict'
const assert=require('node:assert/strict')
const X=require('../public/vendor/xlsx.full.min.js')
const run=require('./excel-browser.cjs')
const serial=Date.parse('2026-12-23')/86400000+25569
const fx=(f,v)=>({t:'n',f,v})
function book(records){
  const wb=X.utils.book_new()
  for(const [n,range,cells,hidden] of records){
    const s={'!ref':range,'!rows':[]}
    for(const [a,v] of Object.entries(cells))s[a]=typeof v==='object'?v:{v,t:typeof v==='number'?'n':'s'}
    for(const r of hidden)s['!rows'][r-1]={hidden:true,hpt:19}
    if(n==='12.22')s['!merges']=['A5:C5','A6:C6','A7:C7','A8:C8'].map(X.utils.decode_range)
    X.utils.book_append_sheet(wb,s,n)
  }
  return Array.from(X.write(wb,{type:'buffer',bookType:'xlsx'}))
}
const ledger=book([['12.22','A1:J38',{
  D3:serial-1,E4:'수입',F4:'지출',A5:'현금',D5:300,E5:20,F5:10,G5:fx('D5+E5-F5',310),
  A6:'기존',D6:0,G6:fx('D6+E6-F6',0),A7:'예금계',D7:0,E7:fx('SUM(E6:E6)',0),F7:fx('SUM(F6:F6)',0),G7:fx('SUM(G6:G6)',0),
  A8:'가용현금',D8:300,E8:fx('E5+E7',20),F8:fx('F5+F7',10),G8:fx('G5+G7',310),
  A20:'현금',B20:'12/22 가상 이전 고객 간병비',G20:20,H20:'이전 비고',B21:'카드수입',
  G24:fx('SUM(G20:G23)',20),G25:10,B25:'전일 이체',G28:fx('SUM(G25:G27)',10),
  A29:'지출내역',B30:'전일 과목',D30:'전일 업체',E30:'전일 거래',G30:10,
  G33:fx('SUM(G30:G32)',10),G35:10,G38:fx('SUM(G35:G37)',10)
},[21,22,23,26,27,31,32,36,37]]])
const generic=book([
  ['11월','A1:D5',{A1:'지난달'},[]],
  ['12월','A1:E10',{A1:'거래일',B1:'내역',C1:'금액',A2:serial-1,B2:'전일',C2:100,A3:serial,B3:'당일',C3:20,C6:fx('SUM(C2:C5)',120),D9:'내 항목',D10:fx('D8+D9',0)},[8]]
])
run(async({p,width,writes,valid})=>{
  p.setDefaultTimeout(15000)
  async function open(code,bytes,day='2026-12-23'){
    await p.evaluate(async({code,bytes,day})=>{
      const el=document.getElementById('writer')
      if(window.editor){editor.dispose();el.close()}
      el.showModal()
      const file=new File([new Uint8Array(bytes)],'test.xlsx')
      window.editor=new FormGrid(el,()=>{},()=>{})
      await editor.open({file,day,code,kind:code==='ledger'?'ledger':'other',g:2,refs:[]},'test:'+day,null,'테스트')
    },{code,bytes,day})
  }
  async function written(){
    const bytes=await p.evaluate(async()=>Array.from(new Uint8Array(await (await FormExport.create(editor.input.file,editor.changes())).arrayBuffer())))
    return X.read(Buffer.from(bytes),{type:'buffer',cellStyles:true})
  }
  const count=(role,n)=>p.waitForFunction(([role,n])=>!editor.working&&!editor.needsRefresh&&document.querySelector(`[data-role="${role}"] b`)?.textContent===n,[role,n])
  const fill=async(value)=>{
    await p.fill('#sh-edit',String(value))
    await p.press('#sh-edit','Enter')
  }
  await open('ledger',ledger,'2026-12-22')
  await count('income','1건')
  await count('expense','1건')
  const ordinary=X.read(Uint8Array.from(ledger),{type:'array',cellStyles:true})
  for(const addr of ['G25','G35'])delete ordinary.Sheets['12.22'][addr]
  await open('ledger',Array.from(X.write(ordinary,{type:'buffer',bookType:'xlsx'})),'2026-12-22')
  for(const role of ['income','expense']){
    await p.click('[data-role="'+role+'"]')
    await p.selectOption('#eg-account','현금')
    await p.fill('#eg-custom','테스트 계좌')
    assert.equal(await p.inputValue('#eg-account'),'')
    if(role==='income')await p.fill('#eg-customKind','신규수입')
    else{
      await p.fill('#eg-category','운송비')
      await p.fill('#eg-payee','테스트')
      await p.fill('#eg-detail','배송')
    }
    await p.fill('#eg-amount','123')
    await p.click('#eg-submit')
    await p.waitForFunction(()=>!document.querySelector('#sh-picker[open]')||document.querySelector('#eg-error:not([hidden])'))
    assert.equal(await p.locator('#eg-error:not([hidden])').count(),0,await p.locator('#eg-error').allTextContents().then(a=>a.join()))
    await count(role,'2건')
  }
  const copy=(await written()).Sheets['12.22']
  assert.deepEqual([copy.A23.v,copy.B23.v,copy.A32.v,copy.G32.v],['테스트 계좌','신규수입','테스트 계좌',123])
  assert.deepEqual([copy.A7.v,copy.E7.v,copy.F7.v,copy.G7.v,copy.G8.f],['테스트 계좌',123,123,0,'SUM(G6:G7)'])
  await open('ledger',ledger)
  await count('income','0건')
  await count('expense','0건')
  assert.equal(await p.locator('[data-addr="G20"]').count(),0)
  await p.click('[data-role="income"]')
  if(await p.locator('#eg-list').isVisible())await p.click('#eg-list')
  assert.doesNotMatch(await p.innerText('#sr-list'),/이전 고객|이전 비고/)
  await p.fill('#sr-search','카드수입')
  assert.equal(await p.locator('#sr-list button').count(),1)
  await p.click('[data-line="21"]')
  assert.equal(await p.inputValue('#sh-address'),'G21')
  assert.equal(await p.locator('[data-addr="G22"]').count(),0)
  await fill(500)
  await count('income','1건')
  await p.click('[data-role="expense"]')
  if(await p.locator('#eg-list').isVisible())await p.click('#eg-list')
  await p.click('#sr-new')
  await fill('소모품')
  await p.waitForFunction(()=>!editor.working&&!editor.needsRefresh)
  await p.evaluate(()=>{editor.view.go('G30');editor.view.begin()})
  await fill(200)
  await count('expense','1건')
  const saved=await written(),newTab=saved.Sheets['12.23']
  assert.equal(saved.Sheets['12.22'].G20.v,20)
  assert.ok(saved.Sheets['12.22']['!rows'][20].hidden)
  assert.ok(!newTab['!rows'][20]?.hidden&&newTab['!rows'][19].hidden)
  assert.equal(newTab.G24.v,500)
  assert.equal(newTab.G33.v,200)
  assert.equal(newTab.B30.v,'소모품')
  assert.ok(!newTab.D30?.v&&!newTab.H20?.v&&!newTab.B25?.v)
  await p.evaluate(()=>editor.view.go('B30'))
  await p.click('#sh-erase')
  await count('expense','0건')
  const removed=(await written()).Sheets['12.23']
  assert.equal(removed.G33.v,0)
  assert.ok(removed['!rows'][29].hidden)
  await open('workbook',generic)
  assert.equal(await p.evaluate(()=>editor.model.sheet),'12월')
  await p.click('[data-role="detail"]')
  assert.equal(await p.inputValue('#sr-mode'),'day')
  assert.equal(await p.locator('[data-line="3"]').count(),1)
  assert.equal(await p.locator('[data-line="2"]').count(),0)
  await p.fill('#sr-day','2026-12-22')
  assert.equal(await p.locator('[data-line="2"]').count(),1)
  await p.click('#sr-close')
  await p.click('#sh-ranges')
  await p.fill('#sr-title','사용자 입력')
  await p.fill('#sr-range','D8:D10')
  await p.click('#sr-form button')
  await count('custom','1행')
  await open('workbook',generic)
  await p.click('[data-role="custom"]')
  await p.selectOption('#sr-mode','all')
  assert.equal(await p.locator('[data-line="10"]').count(),0)
  await p.click('#sr-new')
  await fill(17)
  await count('custom','2행')
  const out=(await written()).Sheets['12월']
  assert.ok(!out['!rows']?.[7]?.hidden)
  assert.equal(out.D8.v,17)
  assert.equal(out.D10.f,'D8+D9')
  assert.equal(out.C2.v,100)
  assert.equal(writes(),0)
  await valid()
  console.log('PASS variable records, day filter, custom ranges, restore and export',width)
},[1360,390]).catch(e=>{console.error(e.stack);process.exitCode=1})
