'use strict'
const {test}=require('node:test')
const assert=require('node:assert/strict')
const fs=require('node:fs')
const path=require('node:path')
const vm=require('node:vm')
const ctx=vm.createContext({FormDrivers:{}})
ctx.self=ctx
for(const script of ['forms-daily','flow-report']){
  vm.runInContext(fs.readFileSync(path.join(__dirname,'../public/'+script+'.js'),'utf8'),ctx)
}
const day='2030-06-03',next='2030-06-04'
const fx=f=>({f,v:0,t:'n'})
function book(cells,name='06.03'){
  const sheet={}
  for(const [addr,value] of Object.entries(cells))
    sheet[addr]=typeof value==='object'?value:{v:value,t:typeof value==='number'?'n':'s'}
  return {SheetNames:[name],Sheets:{[name]:sheet}}
}
function preview(wb,code,day=next,changes={}){
  const value=(n,a)=>changes[a]??wb.Sheets[n]?.[a]?.v
  const cell=(sheet,addr,type,suggest,reason,constant)=>({
    sheet,addr,type,suggest,reason,value:value(sheet,addr),locked:!!wb.Sheets[sheet]?.[addr]?.f&&!constant
  })
  const edits=Object.keys(changes).map(addr=>({addr,raw:changes[addr]}))
  const out=ctx.FormDrivers[code]({wb,code,day,cell,value,edits,sources:{}})
  const fields=out.sections.flatMap(section=>section.rows.flat().filter(c=>c?.addr))
  const get=addr=>fields.find(c=>c.addr===addr)
  const rows=role=>Array.from(out.rowGroups.find(g=>g.role===role).rows)
  return {out,get,rows}
}

test('새 경리일지는 수납 분류만 남기고 날짜, 거래처, 상대 계좌 및 대체 문구를 비운다',()=>{
  const wb=book({
    D3:day,E4:'수입',A5:'현금',A6:'은행1(수입)',
    A20:'은행1',B20:'6/1 병원비 현금수입',G20:3,H20:'이전 수납',
    A21:'임시 거래처',B21:'이전 대상자 외 2인 중간정산',D21:'거래처 상세',G21:2,
    B22:'건강보험',D22:'국민건강초심',B23:'기존 거래처',G23:fx('4+5'),G24:fx('G21'),
    B25:'카드수입',G26:fx('SUM($G$20:$G$25)'),
    A27:'은행1',B27:'전일 계좌 대체',G27:5,G29:fx('SUM(G27:G28)'),
    A30:'지출내역',B31:'기존 과목',D31:'가상 상점',E31:'거래 내역',G31:4,H31:'기존 계좌',J31:'메모',
    G33:1,D33:'합계 밖 거래처',G34:fx('SUM(G31:G32)'),
    B35:'이체 문구',G36:2,B39:'합계 밖',G40:fx('SUM(G37:G38)')
  })
  const before=JSON.stringify(wb),{out,get,rows}=preview(wb,'ledger')
  assert.deepEqual(rows('income'),[20,21,22,23,24,25])
  assert.ok(out.clearOnCopy.includes('G23'))
  assert.equal(get('G24').locked,true)
  assert.deepEqual(rows('moveIn'),[27,28])
  assert.deepEqual(rows('expense'),[31,32])
  assert.deepEqual(rows('moveOut'),[37,38])
  assert.equal(get('B20').copyDefault,'병원비현금수입')
  assert.equal(get('B21').copyDefault,'중간정산')
  for(const a of 'B20 G20 H20 A21 B21 D21 G21 B23 B27 G27 B31 D31 E31 G31 H31 J31 G33 D33 B35 G36 B39'.split(' ')){
    assert.ok(out.clearOnCopy.includes(a),a)
    assert.ok(get(a).suggest!==undefined,a)
  }
  for(const a of ['A20','B22','D22','G24','B25','A27'])assert.ok(!out.clearOnCopy.includes(a),a)
  const existing=preview(wb,'ledger',day)
  assert.equal(existing.out.copyTo,undefined)
  assert.equal(existing.out.clearOnCopy,undefined)
  assert.equal(existing.get('D21').value,'거래처 상세')
  assert.equal(existing.get('G23').locked,true)
  assert.ok(existing.rows('income').includes(23))
  const changed=preview(wb,'ledger',next,{B20:'신규 분류',G20:30,G21:''})
  assert.equal(changed.get('B20').suggest,undefined)
  assert.equal(changed.out.formulaCache.G26,30)
  assert.equal(JSON.stringify(wb),before)
})

test('보고서의 인원·카드·수입·지출 영역은 당일 양식을 따르고 자동 연동에서도 이전 내역을 비운다',()=>{
  for(const k of [0,3]){
    const wb=book({
      B2:'총무과 일일보고서',E5:day,B8:k?'당일휴가':'',B10:k?'익일휴가':'',C8:'기존 소속',D8:'전일 휴가자',
      D10:'다음 휴가자',B12:'구분',B13:'입사자',D13:'기존 입사자',B14:'퇴사자',D14:'기존 퇴사자',
      '!merges':k?[]:[{s:{r:7,c:1},e:{r:8,c:1}},{s:{r:9,c:1},e:{r:10,c:1}}],
      ['C'+(18+k)]:'병원비 계좌수입',['C'+(19+k)]:'기존 업체 및 개인명',['D'+(19+k)]:20,
      ['D'+(20+k)]:fx('SUM(D'+(18+k)+':D'+(19+k)+')'),
      ['C'+(21+k)]:'기존 과목',['D'+(21+k)]:15,['E'+(21+k)]:'기존 비고',
      ['D'+(23+k)]:fx('SUM(D'+(21+k)+':D'+(22+k)+')'),
      ['B'+(27+k)]:'기존 가맹점',['D'+(27+k)]:'기존 부서',['E'+(27+k)]:10,['F'+(27+k)]:'기존 내역',
      ['E'+(29+k)]:fx('SUM(E'+(27+k)+':E'+(28+k)+')')
    })
    const {out,rows}=preview(wb,'report')
    assert.deepEqual(rows('leave'),[8,9])
    assert.deepEqual(rows('nextLeave'),[10,11])
    assert.deepEqual(rows('join'),[13])
    assert.deepEqual(rows('exit'),[14])
    assert.deepEqual(rows('income'),[18+k,19+k])
    assert.deepEqual(rows('expense'),[21+k,22+k])
    assert.deepEqual(rows('card'),[27+k,28+k])
    const plan=ctx.FlowReport.plan({wb,day:next,source:{income:{bank:2},expenses:[{id:'x',category:'당일 과목',amount:4}]}})
    assert.equal(plan.valid,true)
    assert.equal(plan.matched,2)
    assert.equal(plan.edits.find(e=>e.addr==='D'+(18+k)).raw,2)
    for(const clear of [out.clearOnCopy,plan.clearOnCopy]){
      for(const a of ['C8','D8','D10','D13','D14','C'+(19+k),'D'+(19+k),'C'+(21+k),'E'+(21+k),
        'B'+(27+k),'D'+(27+k),'E'+(27+k),'F'+(27+k)])assert.ok(clear.includes(a),a)
      assert.ok(!clear.includes('C'+(18+k)))
    }
  }
})

test('월별 장부는 기존 계정 표기를 유지하고 새 달에 날짜·금액·거래 내역을 복제하지 않는다',()=>{
  const wb=book({
    A5:'기간 2030년 05월',G6:'전일잔액',K6:'수입',A7:'현금',A8:'은행1',A9:'총계',
    A18:'현금',C18:'2030-05-01',G18:'지난 수입',K18:'내역',S18:3,W18:'비고',S20:fx('SUM(S18:V19)'),
    A25:'전월 임시 거래처',G25:'지난 지출',S25:5,S27:fx('SUM(S25:V26)')
  },'2030.05')
  const {out,rows}=preview(wb,'ledger')
  assert.deepEqual(rows('income'),[18,19])
  assert.deepEqual(rows('expense'),[25,26])
  assert.equal(out.copyTo,'2030.06')
  for(const a of ['C18','G18','K18','S18','W18','A25','G25','S25'])assert.ok(out.clearOnCopy.includes(a),a)
  assert.ok(!out.clearOnCopy.includes('A18'))
  assert.equal(out.formulaCache.S20,0)
})
