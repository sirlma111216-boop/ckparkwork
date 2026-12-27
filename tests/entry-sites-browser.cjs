'use strict'
// Site ledgers in an isolated browser. Optional real fixtures are read into
// memory only. FormExport returns a Blob, never a native file handle.
const assert=require('node:assert/strict')
const X=require('../public/vendor/xlsx.full.min.js'),fs=require('node:fs')
const run=require('./excel-browser.cjs')
const day='2026-12-29',stamp=Date.parse(day)/86400000+25569
function fixture(){
  const wb=X.utils.book_new(),fx=f=>({t:'n',f,v:0}),sheet={'!ref':'A1:AH28'}
  const fields={A5:'2026년 12월 1일 ~ 2026년 12월 31일',G6:'전일잔액',K6:'수 입',O6:'지 출',
    A7:'국민은행',G7:100,A8:'새마을금고',A9:'총계',S7:fx('G7+K7-O7'),S8:fx('G8+K8-O8'),
    A14:'국민',A17:'새마을',A22:'국민',A25:'새마을',S19:fx('SUM(S14:V18)'),S27:fx('SUM(S22:V26)')}
  for(const r of [13,21])Object.assign(fields,{['A'+r]:'구분',['C'+r]:'날짜',['G'+r]:'계정',['K'+r]:'내역',['S'+r]:'금액',['W'+r]:'비고'})
  for(const [a,v] of Object.entries(fields))sheet[a]=typeof v==='object'?v:{t:typeof v==='number'?'n':'s',v}
  sheet['!merges']=['A14:B16','A17:B18','A22:B24','A25:B26'].map(X.utils.decode_range)
  X.utils.book_append_sheet(wb,sheet,'2026.12')
  return X.write(wb,{type:'buffer',bookType:'xlsx'})
}
const originals=process.env.WORKSPACE_SITE_FILES?.split(';')
const load=bytes=>X.read(Buffer.from(bytes),{type:'buffer',cellStyles:true})
run(async({p,valid})=>{
  p.setDefaultTimeout(18000)
  const ready=()=>p.waitForFunction(()=>!editor.working&&!editor.needsRefresh)
  const open=async(g,bytes)=>{
    await p.evaluate(async({g,bytes,day})=>{
      const el=document.getElementById('writer')
      if(window.editor){editor.dispose();el.close()}
      el.showModal()
      const file=new File([new Uint8Array(bytes)],'test.xlsx')
      window.editor=new FormGrid(el,()=>{},()=>{})
      await editor.open({file,day,code:'ledger',kind:'ledger',g,refs:[]},'test:'+g,null,'테스트')
    },{g,bytes:Array.from(bytes),day})
    await ready()
  }
  const transaction=async(role,amount,account='국민',dupe=false)=>{
    await p.click('#sh-rows [data-role="'+role+'"]')
    if(!originals&&account==='새마을')await p.fill('#eg-custom','선택 전 임시 입력')
    await p.selectOption('#eg-account',account)
    await p.fill('#eg-category','가상계정')
    await p.fill('#eg-detail','모의 거래')
    await p.fill('#eg-amount',String(amount))
    const row=Number((await p.innerText('#eg-preview')).match(/원본 (\d+)행/)[1])
    await p.click('#eg-submit')
    if(dupe){
      await p.waitForSelector('#eg-confirm')
      await p.click('#eg-cancel')
      return
    }
    await p.waitForSelector('#sh-picker',{state:'hidden'})
    await ready()
    assert.ok(await p.isHidden('#sh-account'))
    return row
  }
  const exportCopy=()=>p.evaluate(async()=>Array.from(new Uint8Array(await (await FormExport.create(editor.input.file,editor.changes())).arrayBuffer())))
  for(const g of [1,3]){
    const bytes=originals?fs.readFileSync(originals[g===1?0:1]):fixture(),orig=load(bytes)
    await open(g,bytes)
    if(originals){
      await p.click('#sh-rows [data-role=expense]')
      assert.match(await p.innerText('#eg-body'),/전월/)
      await p.click('#eg-resolve')
      await ready()
      assert.ok(await p.isHidden('#fs-clean-month'))
    }
    const i=await transaction('income',61500),e=await transaction('expense',3750)
    const [expectedI,expectedE,bank,sumI,sumE]=originals?g===1?[27,40,9,36,80]:[16,34,10,30,56]:[14,22,7,19,27]
    assert.deepEqual([i,e],[expectedI,expectedE])
    const out=await exportCopy(),wb=load(out),s=wb.Sheets['2026.12']
    assert.deepEqual(s['!merges'],orig.Sheets['2026.12']['!merges'])
    assert.deepEqual([s['C'+i]?.v,s['C'+e]?.v,s['S'+i]?.v,s['S'+e]?.v],[stamp,stamp,61500,3750])
    assert.deepEqual([s['K'+bank]?.v,s['O'+bank]?.v],[61500,3750])
    assert.deepEqual([s['S'+sumI]?.v,s['S'+sumE]?.v],[61500,3750])
    for(const a of Object.keys(orig.Sheets['2026.12']).filter(a=>/^A\d+$/.test(a)&&a!=='A5'))
      assert.ok(s[a]?.v===orig.Sheets['2026.12'][a].v,'account label preserved at '+a)
    if(originals){
      const a=wb.Sheets['2026.11'],b=orig.Sheets['2026.11']
      const keys=new Set([...Object.keys(a),...Object.keys(b)])
      // SheetJS may derive different pixel widths from the same underlying
      // Excel column widths after parsing another workbook.
      assert.deepEqual([...keys].filter(k=>k!=='!cols'&&JSON.stringify(a[k])!==JSON.stringify(b[k])),[])
      assert.ok(a['!cols'].every((c,i)=>c?.width===b['!cols'][i]?.width&&c?.hidden===b['!cols'][i]?.hidden))
    }
    await open(g,out)
    await transaction('expense',3750,'국민',true)
    const n=await transaction('expense',2000,'새마을')
    const saved=load(await exportCopy()).Sheets['2026.12']
    if(!originals)assert.equal(saved['W'+n]?.v,undefined)
    assert.deepEqual([saved['S'+n]?.v,saved['S'+sumE]?.v,saved['O'+bank]?.v],[2000,5750,3750])
    await valid()
    console.log('verified',g,i,e,n)
  }
},originals?[1250]:[1250,390]).catch(e=>{console.error(e);process.exitCode=1})
