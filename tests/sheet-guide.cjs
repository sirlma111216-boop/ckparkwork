'use strict'
const test=require('node:test'),assert=require('node:assert/strict')
const fs=require('node:fs'),vm=require('node:vm')
const guide=vm.runInNewContext(fs.readFileSync('public/sheet-guide.js','utf8')+'\nSheetGuide',{$:()=>null})
function view(formula,extras={}){
  return {
    p:{sheet:'day',visible:['prev','day'],cells:{G116:{f:formula}},groups:[{role:'income',title:'수입내역',inputs:['B','G'],keys:['G'],items:[{r:42},{r:115}]}],...extras},
    g:{key:()=>'',input:{g:2,code:'ledger'},fixedDate:()=>false,model:{sections:[]}},
    entries:new Map(),field:()=>({locked:!!formula}),coord:()=>true
  }
}
test('a total guides to detail rows, never edits the formula',()=>{
  const r=guide.explain(view('SUM($G$20:$G$115)'),'G116')
  assert.equal(r.mode,'자동 계산')
  assert.match(r.label,/수입내역 합계/)
  assert.match(r.why,/G20:G115/)
  assert.deepEqual(Array.from(r.buttons,b=>b.label),['수입내역 열기'])
})
test('protected sheets, previews and input dates explain their own constraint',()=>{
  assert.match(guide.explain(view('D5+E5-F5',{protected:true}),'G116').why,/보호/)
  assert.match(guide.explain(view('SUM(G20:G115)',{preview:true}),'G116').why,/이전 시트/)
  const v=view(null)
  v.g.fixedDate=()=>true;v.field=()=>({locked:true})
  assert.match(guide.explain(v,'D3').why,/작성일/)
  assert.match(guide.explain(view(null),'G42').why,/병원비/)
})
test('a referenced sheet is not mistaken for an address on the current sheet',()=>{
  const a=guide.explain(view("'prev'!$D$4+E5"),'G116')
  assert.equal(a.buttons[0].label,'prev 시트 보기')
  assert.equal(guide.refs('SUM([old.xlsx]Sheet!G1:G3)').length,0)
  assert.equal(guide.refs('IF(A4="G20",D5,0)').length,2)
})
