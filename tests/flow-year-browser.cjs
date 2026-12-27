// Optional private fixture. Set CK_MONTH_TEMPLATE to the November 2026
// hospital workbook. Only a byte copy is used inside an isolated browser.
'use strict'
const assert=require('node:assert/strict')
const fs=require('node:fs')
const X=require('../public/vendor/xlsx.full.min.js')
const run=require('./excel-browser.cjs')
const file=process.env.CK_MONTH_TEMPLATE
const serial=day=>Date.parse(day)/86400000+25569
const formula=f=>({t:'n',f,v:0})
function ledger(day,scale){
  const ws={'!ref':'A1:J36'}
  const sheet=day.slice(5).replace('-','.')
  const data={
    D3:serial(day),E4:'수입',F4:'지출',
    B20:'병원비 계좌수입',G20:130000*scale,
    B21:'병원비 현금수입',G21:15000*scale,
    B22:'간병비',G22:50000*scale,
    B23:'카드수입',G23:32000*scale,
    B24:'건강보험',G24:33000*scale,
    G25:formula('SUM(G20:G24)'),G28:formula('SUM(G26:G27)'),
    A29:'지출내역',B30:'소모품',D30:'시험상점',E30:'가상 지출',G30:23000*scale,
    G33:formula('SUM(G30:G32)'),G36:formula('SUM(G34:G35)')
  }
  for(const [a,v] of Object.entries(data))ws[a]=typeof v==='object'?v:{t:typeof v==='number'?'n':'s',v}
  const b=X.utils.book_new()
  X.utils.book_append_sheet(b,ws,sheet)
  return {day,sheet,body:X.write(b,{type:'base64',bookType:'xlsx'})}
}
const read=bytes=>X.read(Buffer.from(bytes),{type:'buffer',bookFiles:true,cellStyles:true})
function verify(bytes,ym,expected={}){
  const wb=read(bytes)
  const label=ym.replace('-','.')
  assert.deepEqual(wb.SheetNames,['수입('+label+')','지출('+label+')'])
  const [income,expense]=wb.SheetNames.map(n=>wb.Sheets[n])
  assert.ok(!wb.keys.some(s=>/comment|drawing|sheet3|sharedStrings|printerSettings|calcChain|docProps/i.test(s)))
  for(const ws of [income,expense])assert.equal(ws.A2.v,'('+label+')')
  assert.equal(income['!merges'].length,370)
  assert.equal(expense['!merges'].length,3)
  assert.equal(Object.keys(income).filter(a=>income[a].f).length,56)
  assert.equal(income.Q78.f,'SUM(Q8:Q77)')
  assert.equal(expense.E153.f,'SUM(E5:E152)')
  const scale=Object.values(expected).reduce((n,x)=>n+x,0)
  const days=new Date(Date.UTC(+ym.slice(0,4),+ym.slice(5),0)).getUTCDate()
  for(let d=1;d<=35;d++){
    const r=6+d*2
    const date=d<=days?serial(ym+'-'+String(d).padStart(2,'0')):undefined
    assert.equal(income['A'+r]?.v,date)
    assert.equal(income['A'+(r+1)]?.v,undefined)
    assert.equal(Boolean(income['!rows'][r-1].hidden),d>days)
    const x=expected[d]||0
    assert.equal(income['Q'+r].v,x*260000)
    const slots=x?{['B'+r]:33000*x,['J'+r]:'병원비 현금수입',['K'+r]:15000*x,
      ['J'+(r+1)]:'병원비 계좌수입',['K'+(r+1)]:130000*x,['M'+r]:32000*x,['N'+r]:50000*x}:{}
    for(const c of 'BCDEFGHIJKLMNOP')for(const n of [r,r+1])
      assert.equal(income[c+n]?.v,slots[c+n],c+n)
  }
  for(const a of ['E83','E84','E85','E86','E87'])assert.equal(income[a]?.v,undefined)
  for(const [a,n] of Object.entries({B78:33000,K78:145000,M78:32000,N78:50000,Q78:260000,G83:32000,G84:228000,G85:260000,I84:228000}))
    assert.equal(income[a].v,n*scale,a)
  assert.equal(expense.E153.v,23000*scale)
  const dates=Object.keys(expected)
  for(let r=5;r<=152;r++){
    const d=dates[r-5]
    const line=d?[serial(ym+'-'+d.padStart(2,'0')),'시험상점','가상 지출',23000*expected[d],'소모품']:[]
    for(const [i,col] of Array.from('BCDEFG').entries())assert.equal(expense[col+r]?.v,line[i],col+r)
  }
}
async function simulate({p,writes,valid}){
  const original=fs.readFileSync(file)
  p.setDefaultTimeout(30000)
  await p.evaluate(async encoded=>{
    const root=await (await navigator.storage.getDirectory()).getDirectoryHandle('연말 테스트',{create:true})
    const donor=await root.getFileHandle('병원 수입지출내역(2026.11).xlsx',{create:true})
    const w=await donor.createWritable()
    await w.write(Uint8Array.from(atob(encoded),c=>c.charCodeAt(0)))
    await w.close()
    await ExcelFolder.rescan(root)
  },original.toString('base64'))
  await p.waitForFunction(()=>ExcelLinks.notice.includes('사용 가능')&&[...ExcelLinks.rows.values()].some(r=>r.checked&&r.flowMonths?.includes('2026-11')))
  const create=async(prev,ym)=>p.evaluate(async([prev,ym])=>{
    const src=[...ExcelLinks.rows.values()].find(r=>r.flowMonths?.includes(prev))
    const next=await ExcelLinks.newMonth(src,ym)
    return {id:next.id,months:next.flowMonths}
  },[prev,ym])
  const snapshot=id=>p.evaluate(async id=>{
    const f=await ExcelLinks.rows.get(id).handle.getFile()
    return Array.from(new Uint8Array(await f.arrayBuffer()))
  },id)
  async function apply(id,day,x){
    const result=await p.evaluate(async({id,day,sheet,body})=>{
      const file=new File([Uint8Array.from(atob(body),c=>c.charCodeAt(0))],'경리일지.xlsx')
      const worker=new Worker('flow-worker.js')
      const ask=job=>new Promise((resolve,reject)=>{
        worker.onmessage=e=>e.data.error?reject(Error(e.data.error)):resolve(e.data.result)
        worker.onerror=()=>reject(Error('worker failure'))
        worker.postMessage({...job,day})
      })
      try{
        const edited=['G20','G21','G22','G23','G24','G30']
        const src=await ask({file,kind:'ledger',sheet,edited})
        if(!src.valid||src.issues.length)return src
        const target=await ExcelLinks.read(id)
        const key='flow:history:'+id+':'+day,previous=await SheetStore.get(key)
        const plan=await ask({kind:'monthly',file:target.file,previous})
        if(!plan.valid||plan.issues.length)return plan
        if(plan.edits.length){
          const blob=await FormExport.create(target.file,plan)
          await ExcelLinks.write(id,target.hash,blob,day,target.refs)
          await SheetStore.commit([[key,{flow:true,records:plan.records}]])
        }
        return {valid:true,count:plan.edits.length}
      }finally{worker.terminate()}
    },{id,...ledger(day,x)})
    assert.equal(result.valid,true,JSON.stringify(result.issues))
    assert.equal(typeof result.count,'number',JSON.stringify(result.issues))
    return result.count
  }
  const dec=await create('2026-11','2026-12')
  assert.deepEqual(dec.months,['2026-12'])
  const expected={}
  verify(await snapshot(dec.id),'2026-12')
  for(const [d,x] of [[29,1],[30,2],[31,3],[29,4]]){
    assert.ok(await apply(dec.id,'2026-12-'+d,x))
    expected[d]=x
    verify(await snapshot(dec.id),'2026-12',expected)
  }
  assert.equal(await apply(dec.id,'2026-12-29',4),0)
  const checkpoint=await snapshot(dec.id)
  const jan=await create('2026-12','2027-01')
  assert.deepEqual(jan.months,['2027-01'])
  verify(await snapshot(jan.id),'2027-01')
  assert.ok(await apply(jan.id,'2027-01-01',5))
  verify(await snapshot(jan.id),'2027-01',{1:5})
  assert.deepEqual(await snapshot(dec.id),checkpoint)
  assert.ok(fs.readFileSync(file).equals(original))
  assert.equal(writes(),0)
  await valid()
  console.log('PASS year rollover, source unchanged, no duplicate entries, correct daily and monthly totals and no stale data')
}
if(file)run(simulate,[1350]).catch(e=>{console.error(e.stack?.slice(0,900));process.exitCode=1})
else console.log('SKIP local month fixture unavailable')
