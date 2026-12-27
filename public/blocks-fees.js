// Earlier management-fee forms have different header positions, store counts,
// rate tables and charge columns. Navigation hints stay separate from the
// current template's calculation rules; never write or erase a guessed amount.
;(()=>{
  'use strict'
  const subtotal=/^(?:소계|합계|총계|계)$/
  function detect({ws,kind,first,last,value,block,groups}){
    if(!['feeTotal','feeDetail'].includes(kind))return groups
    const cols=Array.from({length:40},(_,i)=>XLSX.utils.encode_col(i))
    const find=(from,to,test)=>{
      for(let r=from;r<=Math.min(last,to);r++)if(test(r))return r
    }
    const numeric=(c,r)=>{
      const cell=ws[c+r]
      return cell&&!cell.f&&!cell.F&&(cell.t==='n'||cell.t==='z'||/^[+-]?[\d,]+(?:\.\d+)?$/.test(value(c,r)))
    }
    const add=(title,labelColumns)=>{
      const append=block(title)
      return (r,columns)=>{
        const usable=columns.filter(c=>numeric(c,r))
        if(!usable.length)return
        const n=groups.length
        append(r,usable,usable,usable[0])
        if(groups.length>n)groups[n].labelColumns=labelColumns
      }
    }
    const headerEnd=first+15
    const summary=find(first,headerEnd,r=>
      value('M',r)==='전월부과액'&&value('S',r)==='금월부과액'||
      value('P',r)==='금월부과액'&&/관리비부과.*총괄/.test(value('A',first)))
    if(summary){
      const currentOnly=value('P',summary)==='금월부과액'
      const total=find(summary+2,summary+56,r=>subtotal.test(value('A',r)))
      if(!total||!find(summary+1,total-1,r=>/일반관리비|장기수선/.test(value('D',r))))return groups
      const previous=add('전월 부과액',['D','F']),current=add('금월 부과액',['D','F'])
      for(let r=summary+1;r<total;r++){
        if(!value('D',r)&&!value('F',r)||['A','D','F'].some(c=>subtotal.test(value(c,r))))continue
        if(!currentOnly)previous(r,['M'])
        current(r,[currentOnly?'P':'S'])
      }
      // Each utility table has its own amount and usage headings and unit.
      // Avoid arithmetic explanations and adjacent billing examples.
      for(let h=total+1;h<=Math.min(last,total+200);h++){
        const a=value('A',h),g=value('G',h)
        if(/^사용량/.test(g)&&/^금액/.test(value('L',h))){
          const water=/m3|수도/i.test(g+value('A',h+2)+value('A',h+3))
          const elec=/kwh|전기/i.test(g+value('A',h+2)+value('A',h+3))
          if(water===elec)continue
          const meter=add(water?'수도 사용량·금액':'전기 사용량·금액',['A'])
          for(let r=h+1;r<=Math.min(last,h+7);r++){
            const label=value('A',r)
            if(!/^(총사용량|점포|전용|공용|전력|TV수신료|부가세)/i.test(label))break
            meter(r,['G','L'])
          }
          continue
        }
        let cells,title
        if(/^금액/.test(value('K',h))&&/^비고/.test(value('U',h))){
          cells=['K']
          title=value('A',h-1).replace(/^\d+[.)]/,'').replace(/발생내역.*$/,'')
          if(!/^(일반관리비|청소비|시설및방범관리비|관리직등|기타수리비)$/.test(title))title='관리비 발생 금액'
        }else if(/보험료총금액/.test(value('F',h))&&/당월발생금액/.test(value('J',h))){
          cells=['F','J','N'];title='화재보험료'
        }else if(/당월발생금액/.test(g)&&/부과면적/.test(value('M',h))){
          cells=['G','M','S'];title='장기수선충당금'
        }else if(/부과면적/.test(g)&&/방화관리/.test(value('M',h))&&/전기안전/.test(value('S',h))){
          cells=['G','M','S'];title='방화·전기안전관리'
        }
        if(!cells||subtotal.test(a))continue
        const end=find(h+2,h+20,r=>subtotal.test(value('A',r)))
        if(!end)continue
        const fee=add(title,cells[0]==='K'?['B']:['A'])
        for(let r=h+1;r<end;r++){
          if(cells[0]==='K'?!value('B',r):!value('A',r))continue
          fee(r,cells)
        }
      }
      return groups
    }
    const header=find(first,headerEnd,r=>
      /^(호수|호실)$/.test(value('A',r))&&/^상호/.test(value('B',r))&&/면적|평수/.test(value('C',r))&&
      /전기.*사용량/.test(value('D',r))&&/수도.*사용량/.test(value('E',r)))
    if(!header)return groups
    const sum=find(header+2,header+300,r=>subtotal.test(value('A',r)))
    const pay=cols.findIndex(c=>/총납부/.test(value(c,header)))
    if(!sum||pay<6)return groups
    const meter=add('점포별 면적·사용량',['A','B'])
    const charge=add('점포별 부과 금액',['A','B'])
    const rates=cols.slice(5,pay).filter(c=>{
      const label=value(c,header+1)||value(c,header)
      return !/합계|소계|총계|납부/.test(label)&&/관리|보험|청소|전화|수선|안전|방화|수신료|검사|연체료|정화조|수리|전용|전기료|수도료|기금|부가세/.test(label)
    })
    // The common-area amounts are usually the lower half of a two-line
    // store. Only the row with a store identifier represents a new record.
    for(let r=header+1;r<sum;r++){
      if(!value('A',r)&&!value('B',r)||subtotal.test(value('B',r)))continue
      meter(r,['C','D','E'])
      charge(r,rates)
    }
    const usage=add('전기·수도 검침',['B'])
    const unit=add('부과 단가',[])
    for(let r=sum+1;r<=Math.min(last,sum+100);r++){
      const b=value('B',r)
      if(/^(점포|전용|공용).*전기사용량/.test(b))usage(r,['G','K'])
      else if(/^(점포|전용|공용).*수도사용량/.test(b))usage(r,['F','G','T','U'])
      else if(b==='평당단가'&&value('H',r)==='전체면적')unit(r,['D','I'])
      const prices=cols.filter(c=>/단가$/.test(value(c,r)))
      if(prices.length>=2&&r<last)unit(r+1,prices)
    }
    return groups
  }
  self.FeeBlocks={detect}
})()
