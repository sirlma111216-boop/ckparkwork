'use strict'
const test=require('node:test')
const assert=require('node:assert/strict')
global.XLSX=require('../public/vendor/xlsx.full.min.js')
global.self=global
require('../public/blocks-books.js')
require('../public/sheet-blocks.js')
const sum=f=>({t:'n',v:30,f})
function detect(kind,dict,attrs={},other={}){
  const ws={'!ref':'A1:W105',...attrs}
  for(const [key,val] of Object.entries(dict)){
    ws[key]=typeof val==='object'?val:{v:val,t:typeof val==='number'?'n':'s'}
  }
  const wb={SheetNames:['원본'],Sheets:{원본:ws}}
  const before=JSON.stringify(wb)
  const list=SheetBlocks.detect(wb,{sheet:'원본',rowGroups:[],...other},kind==='monthly'?'workbook':kind,kind)
  assert.equal(JSON.stringify(wb),before)
  return list
}
const ledger={
  A16:'2. 수입 내역',A17:'구분',B17:'내역',F17:'금액',G17:'비고',F18:100,
  B21:'예금 수입계',F21:sum('SUM($F$18:$F$20)'),F22:34,
  B24:'예금 대체계',F24:sum('SUM(F22:F23)'),A25:'총계',F25:sum('F21+F24'),
  A26:'지출내역',A27:'구분',B27:'내역',F27:'금액',G27:'비고',
  B30:'예금지출계',F30:sum('SUM(F28:F29)')
}
test('historical daily book keeps income, expenses and transfers separate in column F',()=>{
  const g=detect('ledger',ledger,{'!rows':{18:{hidden:true}}})
  assert.deepEqual(g.map(t=>[t.title,t.rows]),[['수입내역',[18,20]],['예금대체 입금',[22,23]],['지출내역',[28,29]]])
  assert.ok(g.every(t=>t.inferred&&t.keys.join()==='F'))
})
test('monthly ledger uses merged S:V totals and a separate date field',()=>{
  const groups=detect('ledger',{A11:'수입내역',A12:'구분',C12:'날짜',K12:'내역',S12:'금액',
    C13:46000,S13:20,S14:sum('S13'),S16:sum('SUM(S13:V15)')},
    {'!merges':[XLSX.utils.decode_range('S13:V13')]})
  assert.deepEqual(groups.map(t=>t.rows),[[13,15]])
  assert.equal(groups[0].dateColumn,'C')
})
test('old daily report has personnel, leave and two subtotals without a card area',()=>{
  const g=detect('report',{B7:'구분',C7:'부서',D7:'성명',B8:'당일휴가',B11:'익일휴가',
    B22:'구분',C22:'내용',D22:'금액',E22:'비고',B23:'수입',D23:10,C25:'총계',D25:sum('SUM(D23:D24)'),
    B26:'지출',D26:30,C28:'총계',D28:sum('SUM(D26:D27)')},
    {'!merges':[XLSX.utils.decode_range('B8:B10'),XLSX.utils.decode_range('B11:B12')]})
  assert.deepEqual(g.map(t=>t.rows),[[8,9,10],[11,12],[23,24],[26,27]])
})
test('monthly date matrix protects totals and other worksheets',()=>{
  const g=detect('monthly',{A3:'일자',B3:'양방수입',D3:'한방수입',A4:46000,C4:70,A6:46001,
    A7:'총계',C7:sum('SUM(C4:C6)'),E7:sum('SUM(E4:E6)'),F7:sum('C7+E7')})
  assert.deepEqual(g.map(t=>t.rows),[[4,6],[5]])
  assert.deepEqual(g.map(t=>t.keys),[['C','E'],['C','E']])
  assert.equal(g[1].dateOffset,-1)
})
test('protected sheets and template copies are never auto-grouped as an old book',()=>{
  assert.deepEqual(detect('ledger',ledger,{'!protect':{}}),[])
  assert.deepEqual(detect('ledger',ledger,{},{copyTo:'01.03'}),[])
})
test('archive spines use merged value anchors but exclude printed captions',()=>{
  const dict={A1:'관리번호',A17:'보존기간',A25:'분류번호',A33:'제목',A37:'경리일보',A91:'부서명'}
  const groups=detect('ledger',dict,{'!merges':['A1:H4','A5:H8','A37:H90','A91:H94','A95:H105'].map(s=>XLSX.utils.decode_range(s))})
  assert.deepEqual(groups.map(g=>g.rows),[[5,37,95]])
  assert.equal(groups[0].title,'문서철 표지 · A열')
})
test('paired care income and expenditure matrix retains every month and skips totals',()=>{
  const cells={A3:'수입',A4:'지출',Z1:'합계'}
  for(let i=0;i<12;i++){
    cells[XLSX.utils.encode_col(1+i*2)+2]='간병인수'
    cells[XLSX.utils.encode_col(2+i*2)+2]='금액'
  }
  const groups=detect('monthly',cells,{'!ref':'A1:Z6'})
  assert.equal(groups.length,12)
  assert.deepEqual(groups[11].keys,['X','Y'])
  assert.deepEqual(groups[0].rows,[3,4])
})
test('monthly card statements select the actual charge and exclude discounts and totals',()=>{
  for(const c of ['F','I']){
    const groups=detect('monthly',{B1:'사용일',C1:'사용가맹점',[c+1]:'이번달결제금액',B6:'03/10',
      C6:'테스트',[c+6]:'-50,000',K6:500,B7:'03/11',C7:'가상점포',[c+7]:200,A8:'합계',[c+8]:sum('SUM('+c+'6:'+c+'7)')})
    assert.deepEqual(groups.map(g=>g.rows),[[6,7]])
    assert.deepEqual(groups[0].keys,[c])
    assert.equal(groups[0].dateColumn,'B')
  }
})
test('old insurance matrix includes recorded amounts even where a subtotal ends early',()=>{
  const g=detect('monthly',{A3:'일자',B3:'의보',C3:'보호',D3:'자보',E3:'산재',F3:'기타',
    B4:30,B8:24,A9:'총계',B9:sum('SUM(B4:B6)'),B10:12})
  assert.deepEqual(g.map(t=>t.rows),[[4,8]])
})
