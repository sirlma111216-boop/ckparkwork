'use strict'
const test=require('node:test'),assert=require('node:assert/strict')
const fs=require('node:fs'),vm=require('node:vm')
const XLSX=require('../public/vendor/xlsx.full.min.js')
const day='2026-11-29',ym=day.slice(0,7)
const dates='2026.11.01 ~ 2026.11.30'
const num=v=>({t:'n',v})
const fx=(f,v)=>({...num(v),f})
const ws=cells=>({'!ref':'A1:AB110',...Object.fromEntries(Object.entries(cells).map(([k,v])=>
  [k,typeof v==='object'?v:typeof v==='string'?{t:'s',v}:num(v)]))})
const workbook=Sheets=>({Sheets,SheetNames:Object.keys(Sheets)})
const file=wb=>new Blob([XLSX.write(wb,{type:'buffer',bookType:'xlsx'})])
function worker(...scripts){
  let reply
  const ctx=vm.createContext({XLSX,TextDecoder,TextEncoder,Blob,DecompressionStream,Response,URL,postMessage:r=>{reply=r}})
  ctx.self=ctx
  ctx.importScripts=(...names)=>{
    for(const name of names)if(!name.startsWith('vendor/'))
      vm.runInContext(fs.readFileSync(require.resolve('../public/'+name),'utf8'),ctx)
  }
  ctx.importScripts(...scripts)
  const send=async data=>{
    reply=null
    await ctx.onmessage({data})
    assert.ok(reply&&!reply.error,reply?.error)
    return reply.model||reply.result
  }
  return {ctx,send}
}
function total(){
  return workbook({
    총괄:ws({A3:'2026년 11월',M4:'전월 부과액',S4:'금월 부과액',D5:'일반관리비',D7:'장기수선충당금',A23:'합계',
      S8:fx('L55',100),S21:8,S23:fx('SUM(S5:X22)-S21',100),I35:100,A52:dates,A66:dates,B105:dates,
      A55:'점포(전용)전기사용량',G55:120,L55:100,A56:'공용전기사용량',G56:10,G68:20,A69:'점포전용수도사용량',A70:'공용 수도 사용량'}),
    출력:ws({B2:fx('총괄!$S$23',100)})
  })
}
function detail(){
  return workbook({
    점포별:ws({A1:'11월 점포별 명세서',A3:dates,A5:'호수',C5:'면적',D5:'전기 사용량',E5:'수도 사용량',L6:'장기수선',
      V6:'부가세',AA5:'총납부금액',C8:60,B8:'가',C10:40,B10:'나',A12:'소계',B25:'점포전용 전기사용량',G25:100,
      B26:'공용전기사용량',G26:10,B38:'전용수도사용량',B39:'공용수도사용량',U8:fx('G25*3',300),
      Z8:fx('ROUND(U8*1.1,0)',330),Z12:fx('SUM(Z8:Z11)',330),AA12:fx('Z12',330)}),
    고지서:ws({A1:fx("'점포별'!Z12",330),A2:fx('SUM(점포별!Z8:Z11)',330),
      A3:{t:'s',v:dates,f:'점포별!A3:Z3'},B1:fx('1+1',123),B2:fx('점포별!G25/0',50)}),
    인쇄:ws({B1:fx('고지서!A1+50',380)})
  })
}
test('direct fee edits hand numeric recalculations to the export plan even after a tab switch',async()=>{
  for(const [kind,wb,sheet,addr,active,target,cell,expected] of [
    ['feeTotal',total(),'총괄','L55','S23','출력','B2',120],
    ['feeDetail',detail(),'점포별','G25','Z12','고지서','A1',396]
  ]){
    const {ctx,send}=worker('forms-worker.js','forms-grid.js')
    const changes=vm.runInContext('(m,edits)=>FormGrid.prototype.changes(m,edits)',ctx)
    const input={file:file(wb),g:1,kind,day,code:'fees',refs:[],sheet,manual:[],edits:[]}
    const initial=await send(input)
    assert.equal(initial.formulaCaches?.length||0,0)
    const edits=[{sheet,addr,raw:120,source:'직접 입력'}]
    for(const selected of [sheet,target]){
      const model=await send({sheet:selected,manual:[],edits})
      const patch=changes(model,edits)
      const get=n=>patch.formulaCaches.find(p=>p.sheet===n)
      assert.equal(get(sheet).values[active],expected)
      assert.equal(get(target).external,true)
      assert.equal(get(target).values[cell],expected)
      assert.equal(patch.edits.length,1)
      if(kind==='feeDetail'){
        assert.deepEqual(Object.keys(get(target).values).sort(),['A1','A2'])
        assert.equal(get('인쇄').values.B1,expected+50)
        if(selected===target)assert.equal(model.paper.cells.A3.f,'점포별!A3:Z3')
      }
    }
    assert.equal((await send({sheet,manual:[],edits:[]})).formulaCaches.length,0)
  }
})
test('cache refresh skips unsupported, array, text, error, protected, hidden and unrelated cells',()=>{
  const {ctx}=worker('sheet-calc.js','sheet-items.js')
  const wb=detail(),s=wb.Sheets.고지서
  Object.assign(s,{
    C1:fx('VLOOKUP(점포별!G25,A1:C2,1,FALSE)',9),C2:fx("'[1]원장'!G25",8),
    C3:fx('C3+점포별!G25',42),C4:{...fx('점포별!G25',100),F:'C4:C5'},
    C6:{t:'e',v:23,f:'#REF!+점포별!G25'},C7:fx('SUM(점포별!G25,점포별!G26)',110)
  })
  wb.Sheets.보호={...ws({A1:fx('점포별!G25',100)}),'!protect':{}}
  wb.SheetNames.push('보호')
  wb.Workbook={Sheets:[{},{},{Hidden:1},{}]}
  const edits=[{sheet:'점포별',addr:'G25',raw:120}],before=JSON.stringify(wb)
  const result=ctx.SheetItems.totals(wb,{sheet:'점포별'},edits,'feeDetail')
  assert.equal(result.length,2)
  assert.deepEqual({...result.find(p=>p.sheet==='고지서').values},{A1:396,A2:396,C7:130})
  assert.equal(JSON.stringify(wb),before)
})
test('linked fee document saves pass calculated results along with the accepted meter edit',async()=>{
  const {send}=worker('rel-worker.js')
  const doc=k=>({id:k,name:k+'.xlsx',rootName:'folder',path:ym+'/'+k+'.xlsx',g:1,k,ym})
  const source=doc('feeTotal'),target=doc('feeDetail')
  const changes=[{sheet:'총괄',addr:'G55',before:100,raw:120}]
  const {links}=await send({source,file:file(total()),day,changes,docs:[source,target]})
  assert.equal(links.length,1)
  const plan=await send({target,file:file(detail()),link:links[0],history:{}})
  assert.equal(plan.issues.length,0)
  assert.equal(plan.edits.length,1)
  assert.equal(plan.edits[0].addr,'G25')
  assert.equal(plan.formulaCaches.find(p=>p.sheet==='점포별').values.Z12,396)
  assert.equal(plan.formulaCaches.find(p=>p.sheet==='고지서').values.A1,396)
  assert.ok(plan.checks.some(c=>c.sheet==='인쇄'&&c.addr==='B1'&&c.formula==='고지서!A1+50'&&c.raw===446))
})
