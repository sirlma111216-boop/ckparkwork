'use strict'
const test=require('node:test')
const assert=require('node:assert/strict')
global.self=global
const X=global.XLSX=require('../public/vendor/xlsx.full.min.js')
require('../public/excel-match.js')
require('../public/sheet-calc.js')
require('../public/rel-cash.js')
const day='2026-12-03',ym=day.slice(0,7),date=Date.parse(day)/86400000+25569
function doc(k,rows,sheet='원본',cells={}){
  const ws=Object.assign(X.utils.aoa_to_sheet(rows),cells)
  return {k,g:2,ym,wb:{SheetNames:[sheet],Sheets:{[sheet]:ws}}}
}
function plan(source,target,changes,extra={}){
  const sheet=source.wb.SheetNames[0],s=source.wb.Sheets[sheet]
  const snapshot=JSON.stringify(target.wb)
  const result=RelCash.plan({source,target,changes:Object.entries(changes).map(([addr,before])=>({sheet,addr,before,raw:s[addr]?.v})),day,ym,...extra})
  assert.equal(JSON.stringify(target.wb),snapshot)
  return result
}
const cash=['날짜','양방현금','한방현금','진료비합계','간병비현금']
const entries=['입금일','입금자','환자명','구분','외래정산','중간정산','중도금','퇴원정산','병원비총계','간병비','총계']
const card=['부서명','카드번호','계정과목','사용부서','이용일자','청구금액','가맹점','사용내역']
const fx=(f,v)=>({t:'n',f,v})
test('cash and combined receipts match by collection day and channel, ignoring formatted zero',()=>{
  const src=doc('cash',[cash,[date,30,0,30,210]])
  const dst=doc('receipt',[cash,[date-1,30,0,30,45],[date,30,'   - ',30,50]])
  const result=plan(src,dst,{E2:50})
  assert.deepEqual(result.edits.map(x=>[x.addr,x.raw,x.expected]),[['E3',210,50]])
  assert.equal(RelCash.period({source:src,changes:[{sheet:'원본',addr:'E2'}],day:'2027-01-05'}),ym)
  const conflict=doc('receipt',[cash,[date,40,0,40,50]])
  assert.equal(plan(src,conflict,{E2:50}).edits.length,0)
  const repeated=doc('receipt',[cash,[date,30,0,30,50],[date,30,0,30,50]])
  assert.equal(plan(src,repeated,{E2:50}).edits.length,0)
})
test('bank settlement keys require channel and people, distinguish multiple deposits, reject a partial settlement',()=>{
  const row=[date,'가상 입금자','가상 수납자','정산',0,100,0,0,100,0,100]
  const prior={F2:50,I2:50,K2:50}
  const src=doc('receipt',[entries,row],'국민')
  const other=row.slice();other[3]='별도'
  const dst=doc('bank',[entries,other,[...row.slice(0,5),50,0,0,50,0,50]],'국민')
  assert.deepEqual(plan(src,dst,prior).edits.map(x=>x.addr),['F3','I3','K3'])
  assert.equal(plan(src,doc('bank',[entries,row],'하나'),prior).edits.length,0)
  src.wb.Sheets['국민'].K2.v=110
  assert.equal(plan(src,dst,prior).edits.length,0)
})
test('a single edited cash component updates a matching receipt and medical subtotal',()=>{
  const src=doc('cash',[cash,[date,35,10,40,15]])
  const dst=doc('receipt',[cash,[date,30,10,40,15]])
  assert.deepEqual(plan(src,dst,{B2:30}).edits.map(x=>[x.addr,x.raw]),[['B2',35],['D2',45]])
  src.wb.Sheets.원본.D2.v=39
  assert.equal(plan(src,dst,{B2:30}).edits.length,0)
})
test('two consecutive bank corrections keep literal totals and linked receipts balanced',()=>{
  const row=[date,'예시','수납','진료',0,100,0,0,100,15,115]
  const make=k=>doc(k,[entries,row],'국민')
  const src=make('bank'),dst=make('receipt'),sheet='국민'
  for(const raw of [110,120,100]){
    const input=[{sheet,addr:'F2',raw}],ws=src.wb.Sheets[sheet]
    const before=ws.F2.v,derived=RelCash.subtotals(src,input)
    assert.deepEqual(derived.map(x=>[x.addr,x.raw]),[['I2',raw],['K2',raw+15]])
    assert.equal(ws.I2.v,before)
    const changes=[...input,...derived].map(x=>({...x,before:ws[x.addr].v,derived:x.source==='자동 합계'}))
    for(const e of changes)ws[e.addr].v=e.raw
    const p=RelCash.plan({source:src,target:dst,changes,day,ym})
    assert.deepEqual(p.edits.map(x=>[x.addr,x.raw]),[['F2',raw],['I2',raw],['K2',raw+15]])
    for(const e of p.edits)dst.wb.Sheets[sheet][e.addr].v=e.raw
  }
})
test('explicit subtotals, old discrepancies, protected cells and formulas are preserved',()=>{
  const source=()=>doc('cash',[cash,[date,30,10,40,15]])
  const input=[{sheet:'원본',addr:'B2',raw:35}]
  const totals=RelCash.subtotals(source(),input)
  assert.deepEqual(totals,[{sheet:'원본',addr:'D2',raw:45,source:'자동 합계'}])
  assert.deepEqual(RelCash.subtotals(source(),[...input,{sheet:'원본',addr:'D2',raw:90}]),[])
  for(const change of [{D2:{t:'n',v:39}},{D2:fx('SUM(B2:C2)',40)},{'!protect':{}},
    {'!rows':[,{hidden:true}]},{'!cols':[,,,{hidden:true}]},{'!merges':[X.utils.decode_range('C2:D2')]}]){
    const src=source()
    Object.assign(src.wb.Sheets.원본,change)
    assert.deepEqual(RelCash.subtotals(src,input),[])
  }
})
test('mirror cells resolve to the original literal totals without replacing formulas',()=>{
  const row=[date,'예시','수납','진료',0,100,0,0,100,15,115]
  const src=doc('bank',[entries,row],'하나',{F2:fx('L2',100),L2:{t:'n',v:100},I2:fx('M2',100),M2:{t:'n',v:100},K2:fx('N2',115),N2:{t:'n',v:115}})
  const edits=RelCash.subtotals(src,[{sheet:'하나',addr:'L2',raw:210}])
  assert.deepEqual(edits.map(x=>[x.addr,x.raw]),[['M2',210],['N2',225]])
  assert.deepEqual(RelCash.subtotals(src,[{sheet:'하나',addr:'J2',raw:20}]).map(x=>[x.addr,x.raw]),[['N2',120]])
  assert.deepEqual(RelCash.subtotals(src,[{sheet:'하나',addr:'L2',raw:210},{sheet:'하나',addr:'C2',raw:'변경'}]),[])
})
test('an automatically derived receipt total never authorizes a bank correction',()=>{
  const src=doc('receipt',[entries,[date,'예시','수납','진료',0,110,0,0,110,15,125]],'국민')
  const dst=doc('bank',[entries,[date,'예시','수납','진료',0,100,0,0,100,15,115]],'국민')
  const changes=[['F2',100,110],['I2',100,110],['K2',115,125]].map(([addr,before,raw])=>({sheet:'국민',addr,before,raw,derived:addr!=='F2'}))
  const p=RelCash.plan({source:src,target:dst,changes,day,ym})
  assert.equal(p.edits.length,0)
  assert.match(p.issues.join(' '),/통장 금액은 유지/)
})
test('source SUM caches may be old or refreshed and are never replaced by literals',()=>{
  for(const cached of [40,45]){
    const src=doc('cash',[cash,[date,35,10,fx('SUM(B2:C2)',cached),15]])
    const dst=doc('receipt',[cash,[date,30,10,40,15]])
    const result=plan(src,dst,{B2:30})
    assert.deepEqual(result.edits.map(x=>[x.addr,x.raw]),[['B2',35],['D2',45]])
    assert.equal(src.wb.Sheets.원본.D2.f,'SUM(B2:C2)')
    src.wb.Sheets.원본.D2.f='ROUND(40,0)'
    assert.equal(plan(src,dst,{B2:30}).edits.length,0)
  }
})
test('an original form shows and exports recomputed literal totals on repeated input',async()=>{
  const fs=require('node:fs'),vm=require('node:vm')
  const lib=f=>fs.readFileSync(require.resolve('../public/'+f),'utf8')
  let reply
  const ctx=vm.createContext({XLSX:X,TextDecoder,TextEncoder,Blob,DecompressionStream,Response,URL,postMessage:r=>{reply=r}})
  ctx.self=ctx
  ctx.importScripts=(...scripts)=>{for(const f of scripts)if(!f.startsWith('vendor/'))vm.runInContext(lib(f),ctx)}
  ctx.importScripts('forms-worker.js','forms-grid.js')
  const changes=vm.runInContext('(m,edits)=>FormGrid.prototype.changes(m,edits)',ctx)
  const sheet='국민',kind='bank'
  const source=doc(kind,[entries,[date,'예시','수납','진료',0,100,0,0,100,15,115]],sheet)
  const file=new Blob([X.write(source.wb,{type:'buffer',bookType:'xlsx'})])
  await ctx.onmessage({data:{file,g:2,kind,day,code:'workbook',refs:[],sheet,manual:[],edits:[]}})
  assert.ok(reply.model,reply.error)
  assert.equal(reply.model.derivedEdits,undefined)
  for(const raw of [110,120]){
    const edits=[{sheet,addr:'F2',raw,source:'직접 입력'}]
    await ctx.onmessage({data:{sheet,manual:[],edits}})
    assert.ok(reply.model,reply.error)
    const {model}=reply
    assert.equal(model.paper.cells.I2.raw,raw)
    assert.equal(model.paper.cells.K2.raw,raw+15)
    const patch=changes(model,edits)
    assert.deepEqual(patch.edits.map(e=>[e.addr,e.raw]),[['F2',raw],['I2',raw],['K2',raw+15]])
  }
})
test('bank mirrors are resolved to real source fields, never edited as formulas',()=>{
  const row=[date,'예시','수납','진료',0,100,0,0,100,0,100]
  const src=doc('bank',[entries,row],'하나',{F2:fx('L2',50),L2:{t:'n',v:100},I2:fx('M2',50),M2:{t:'n',v:100},K2:fx('N2',50),N2:{t:'n',v:100}})
  const dst=doc('receipt',[entries,[...row.slice(0,5),50,0,0,50,0,50]],'하나')
  const p=plan(src,dst,{L2:50,M2:50,N2:50})
  assert.deepEqual(p.edits.map(x=>x.addr),['F2','I2','K2'])
})
const report=()=>doc('report',[[],['','총무과 일일보고서'],[],[],[,,,,date],['','구분','내용'],['','수입','병원비 계좌수입',50],['','','합계',fx('SUM(D7:D7)',50)],['','사용내역','','사용부서','금액'],['','기존','','총무',300],['','합계','','',fx('SUM(E10:E10)',300)]])
test('report and monthly income use a single dated row, medical fees exclude nursing',()=>{
  const src=doc('receipt',[entries,[date,'입금','가상','통원',0,100,0,0,100,20,120]],'국민')
  const prior={F2:50,I2:50,K2:70}
  const p=plan(src,report(),prior)
  assert.deepEqual(p.edits.map(x=>[x.addr,x.expected,x.raw]),[['D7',50,100]])
  const t=doc('monthly',[],undefined,{'!ref':'A1:N10',A5:{v:'입금일'},J6:{v:'양방'},J7:{v:'내역'},K7:{v:'금액'},M6:{v:'카드'},N5:{v:'간병비'},A8:{v:date},K9:{v:50}})
  assert.deepEqual(plan(src,t,prior).edits.map(x=>[x.addr,x.expected,x.raw]),[['K9',50,100]])
})
test('card notes require corroborating department and date, no arbitrary changes to amounts',()=>{
  const src=doc('card',[card,['원무','','','총무',date,300,'매장','수정']])
  const dst=report()
  assert.deepEqual(plan(src,dst,{H2:'기존'}).edits.map(x=>[x.addr,x.raw]),[['B10','수정']])
  src.wb.Sheets.원본.D2.v='타부서'
  assert.equal(plan(src,dst,{H2:'별도'}).edits.length,0)
  assert.equal(plan(src,dst,{F2:100}).edits.length,0)
})
const monthly=()=>doc('monthly',[[],[],[],['번호','지출일','거래처','내역','금액','계정과목'],[1,date,'매장','사무용품',220,'소모품'],[,,,,fx('SUM(E5:E5)',220)]])
const ledger=()=>doc('ledger',[[],[],[,,,date],['지출내역'],['구분','계정과목','','업체명','내역','','금액'],['','소모품','','매장','사무용품','',180],[,,,,,,fx('SUM(G6:G6)',180)]])
test('monthly and legacy daily expenses require a unique date, amount and matching merchant or detail',()=>{
  const s=monthly(),t=ledger()
  assert.deepEqual(plan(s,t,{E5:180}).edits.map(x=>[x.addr,x.expected,x.raw]),[['G6',180,220]])
  assert.deepEqual(plan(t,s,{G6:220}).edits.map(x=>x.addr),['E5'])
  assert.equal(plan(t,s,{G6:220},{standardFlow:true}).edits.length,0)
  t.wb.Sheets.원본.D6.v='별도';t.wb.Sheets.원본.E6.v='다른 건'
  assert.equal(plan(s,t,{E5:180}).edits.length,0)
})
test('different sites and unsupported routes are excluded',()=>{
  const s=monthly(),t=ledger()
  t.g=1
  assert.equal(RelCash.accept(s,t),false)
  assert.equal(plan(s,t,{E5:180}).edits.length,0)
  assert.equal(RelCash.accept(s,{...t,k:'cash',g:2}),false)
})
test('report expense must match vendor, account, amount and date before a correction',()=>{
  const src=monthly()
  const t=doc('report',[[],['','총무과 일일보고서'],[],[],[,,,,date],['','구분','내용'],['','수입','카드수입',50],
    ['','','합계',fx('SUM(D7:D7)',50)],['','지출','소모품',180,'매장 · 사무용품'],['','','합계',fx('SUM(D9:D9)',180)]])
  assert.deepEqual(plan(src,t,{E5:180}).edits.map(x=>[x.addr,x.raw]),[['D9',220]])
  t.wb.Sheets.원본.E9.v='다른 증빙'
  assert.equal(plan(src,t,{E5:180}).edits.length,0)
})
test('only a reconciled incoming invoice can update an exact expense account',()=>{
  const s=doc('sales',[['매입'],['작성일자','거래처','공급가액','세액','사용과목'],[date,'매장',200,20,'일반비']])
  const t=monthly()
  assert.deepEqual(plan(s,t,{E3:'소모품'}).edits.map(x=>[x.addr,x.raw]),[['F5','일반비']])
  s.wb.Sheets.원본.C3.v=210
  assert.equal(plan(s,t,{E3:'소모품'}).edits.length,0)
})
