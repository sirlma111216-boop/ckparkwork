'use strict'
const {test}=require('node:test')
const assert=require('node:assert/strict')
const fs=require('node:fs'),vm=require('node:vm')
const XLSX=require('../public/vendor/xlsx.full.min.js')
const self={}
for(const mod of ['blocks-fees','sheet-blocks']){
  vm.runInNewContext(fs.readFileSync(require.resolve('../public/'+mod+'.js'),'utf8'),{self,XLSX})
}
function inspect(cells,kind='feeTotal'){
  const ws={'!ref':'A1:AA150'}
  for(const [k,v] of Object.entries(cells))ws[k]=typeof v==='object'?v:{v,t:typeof v==='number'?'n':'s'}
  const wb={SheetNames:['표'],Sheets:{표:ws}},before=structuredClone(wb)
  const groups=structuredClone(self.SheetBlocks.detect(wb,{sheet:'표',sections:[]},'fees',kind))
  assert.deepEqual(wb,before)
  for(const g of groups){
    assert.equal(g.inferred,true)
    for(const r of g.rows)for(const c of g.inputs){
      assert.ok(!ws[c+r]?.f&&!ws[c+r]?.F)
      assert.ok(!ws['!rows']?.[r-1]?.hidden)
    }
  }
  return groups
}
const fx=f=>({f,t:'n',v:1})
const entered=groups=>groups.flatMap(g=>g.rows.flatMap(r=>g.inputs.map(c=>c+r)))
test('earlier summaries follow the charge period header and stop at the actual total',()=>{
  for(const h of [4,5]){
    const found=inspect({
      ['M'+h]:'전월 부과액',['S'+h]:'금월 부과액',
      ['D'+(h+1)]:'일반 관리비',['M'+(h+1)]:12,['S'+(h+1)]:fx('K31'),
      F9:'공용전기료',M9:20,S9:21,D11:'청소비',M11:2,S11:3,
      A18:'합 계',M18:34,S18:31,D19:'전화비',M19:20,
      G45:'사용량 (kWh)',L45:'금액 (원)',A46:'총사용량',G46:fx('G47+G48'),L46:17,
      A47:'전용전기사용량',G47:14,L47:fx('G47*2'),A48:'공용전기사용량',G48:3,
      '!rows':{10:{hidden:true}}
    })
    assert.deepEqual(entered(found).sort(),['M'+(h+1),'M9','S9','L46','G47','G48'].sort())
    assert.deepEqual(found[0].labelColumns,['D','F'])
  }
})
test('one-period summaries use P rather than the paired M/S columns',()=>{
  const found=inspect({A1:'관리비 부과 집행 총괄 내역',P5:'금월부과액',D6:'일반관리비',P6:fx('K22'),F13:'전기료',P13:60,M13:4,A18:'합계',P18:60})
  assert.deepEqual(entered(found),['P13'])
})
test('per-store schedules distinguish unit readings, common lines, rate rows and actual payments',()=>{
  for(const unit of ['평수','면적(㎡)']){
    const found=inspect({
      A4:'호 수',B4:'상호',C4:unit,D4:'전기사용량(kWh)',E4:'수도사용량(㎥)',F4:'관리비',F5:'일반관리비',
      H5:'방화관리',S4:'a합계',T4:'b연체료',U4:'총납부금액a+b',A7:1,B7:'가점',C7:1,D7:2,E7:0,
      F7:fx('C7*3'),H7:20,S7:20,T7:5,U7:25,C8:45,D8:54,
      A9:2,B9:'나점',C9:10,D9:fx('D17'),E9:20,F9:13,H9:22,T9:5,
      A11:'소 계',C11:22,D11:10,F11:13,A13:3,C13:40,
      F16:'일반관리비평당단가',I16:'관리단가',F17:55,I17:52
    },'feeDetail')
    assert.deepEqual(entered(found).sort(),['C7','D7','E7','H7','T7','C9','E9','F9','H9','T9','F17','I17'].sort())
  }
})
test('incomplete or protected fee templates do not invent charge rows',()=>{
  const header={M5:'전월부과액',S5:'금월부과액',D6:'일반관리비',M6:15}
  assert.deepEqual(inspect(header),[])
  assert.deepEqual(inspect({...header,A9:'합계','!protect':{}}),[])
  assert.deepEqual(inspect({...header,A9:'합계','!merges':[XLSX.utils.decode_range('D6:M6')]}),[])
  assert.deepEqual(inspect({...header,A9:'합계','!cols':{12:{hidden:true}}}),[])
})
