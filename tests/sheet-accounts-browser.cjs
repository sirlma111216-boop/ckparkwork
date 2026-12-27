'use strict'
// Isolated synthetic workbooks. No linked directory or remote data.
const assert=require('node:assert/strict')
const X=require('../public/vendor/xlsx.full.min.js')
const run=require('./excel-browser.cjs')
const day='2026-12-29',stamp=Date.parse(day)/86400000+25569
const fx=(f,v=0)=>({t:'n',f,v})
function book(tab,range,cells,merges=[]){
  const wb=X.utils.book_new(),s={'!ref':range,'!merges':merges}
  for(const [a,v] of Object.entries(cells))s[a]=typeof v==='object'?v:{v,t:typeof v==='number'?'n':'s'}
  X.utils.book_append_sheet(wb,s,tab)
  return Array.from(X.write(wb,{type:'buffer',bookType:'xlsx'}))
}
const ledger=book('12.29','A1:J38',{
  D3:stamp,E4:'수입',F4:'지출',A5:'현금 (1)',D5:300,G5:fx('D5+E5-F5',300),
  A6:'가상1 (수입)',D6:100,G6:fx('D6+E6-F6',100),
  A7:'같은계좌 (수입)',A8:'같은계좌 (지출)',
  G24:fx('SUM(G20:G23)'),G28:fx('SUM(G25:G27)'),
  A29:'지출내역',G33:fx('SUM(G30:G32)'),G38:fx('SUM(G35:G37)')
})
const site=book('2026.12','A1:W28',{
  A5:'기간',G6:'전월잔액',K6:'수입',O6:'지출',S6:'금일잔액',
  A7:'현금',A8:'가상은행',A9:'총계',G7:0,G8:100,
  A12:'수입내역',A14:'가상',S19:fx('SUM(S14:V18)'),
  A20:'지출내역',S27:fx('SUM(S22:V26)')
},[X.utils.decode_range('A14:B15')])
run(async({p,valid})=>{
  const ready=()=>p.waitForFunction(()=>!editor.working&&!editor.needsRefresh)
  const open=async(g,bytes)=>{
    await p.evaluate(async({g,bytes,day})=>{
      const el=document.getElementById('writer')
      if(window.editor){editor.dispose();el.close()}
      el.showModal()
      const file=new File([new Uint8Array(bytes)],'test.xlsx')
      window.editor=new FormGrid(el,()=>{},()=>{})
      await editor.open({file,day,code:'ledger',kind:'ledger',g,refs:[]},'test:'+g,null,'계좌 테스트')
    },{g,bytes,day})
    await ready()
  }
  const enter=async(addr,value)=>{
    await p.evaluate(a=>{editor.view.go(a);editor.view.begin()},addr)
    await p.fill('#sh-edit',String(value))
    await p.press('#sh-edit','Enter')
    await ready()
  }
  const value=a=>p.evaluate(a=>editor.view.field(a).value,a)
  const banner=p.locator('#sh-account')
  const apply=async i=>{
    await banner.locator('select').selectOption(String(i))
    await banner.locator('[data-apply-account]').click()
    await ready()
  }
  await open(2,ledger)
  assert.ok(await banner.isHidden())
  await enter('G20',150)
  assert.match(await banner.innerText(),/수입 20행 · 계좌 미지정/)
  assert.equal(await banner.locator('option').count(),3)
  await banner.locator('[data-go-account]').click()
  assert.equal(await p.inputValue('#sh-address'),'A20')
  assert.equal(await value('A20'),'')
  assert.ok(await p.locator('[data-addr="A20"].sh-account-error').isVisible())
  await apply(1)
  assert.equal(await value('A20'),'가상1')
  assert.equal(await value('E6'),150)
  assert.ok(await banner.isHidden())
  await enter('A30','없는계좌')
  await enter('G30',80)
  assert.match(await banner.innerText(),/지출 30행 · 계좌 불일치/)
  assert.equal(await value('A30'),'없는계좌')
  await apply(0)
  assert.equal(await value('F5'),80)
  await enter('F5',75)
  assert.match(await banner.innerText(),/지출 합계 차이/)
  await banner.locator('[data-go-account]').click()
  assert.equal(await p.inputValue('#sh-address'),'F5')
  assert.equal(await value('F5'),75)
  await valid()
  for(const g of [1,3]){
    await open(g,site)
    await enter('S15',90)
    assert.ok(await banner.isHidden())
    assert.equal(await value('K8'),90)
    await enter('S16',10)
    assert.match(await banner.innerText(),/수입 16행 · 계좌 미지정/)
    await apply(0)
    assert.equal(await value('K7'),10)
    assert.equal(await value('K8'),90)
    assert.ok(await banner.isHidden())
    await valid()
  }
},[1250,390]).catch(e=>{console.error(e);process.exitCode=1})
