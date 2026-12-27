// Navigation only. In particular a printed tax form may have a second,
// formula-linked copy. Never turn its customer identifiers into input rows.
;(()=>{
  'use strict'
  function detect({ws,model,last,value,writable,groups,block}){
    if(!ws||ws['!protect']||model?.copyTo||groups.length)return groups
    const at=(a,v)=>value(a.replace(/\d+$/,''),Number(a.match(/\d+$/)[0]))===v
    const same=fields=>Object.entries(fields).every(([a,v])=>at(a,v))
    // BLANK and MULBLANK are real BIFF records. The address rectangle
    // alone is insufficient evidence that an XLS cell can be written.
    function make(title,cols,keys){
      const add=block(title)
      return r=>{
        const inputs=cols.filter(c=>{
          const cell=ws[c+r]
          return cell&&!cell.f&&!cell.F&&['z','s','n','str'].includes(cell.t)&&writable(c,r)
        })
        const allowed=keys.filter(c=>inputs.includes(c))
        if(allowed.length)add(r,inputs,allowed,allowed[0])
      }
    }
    const vertical=(c,r,start)=>{
      const f=String(ws[c+r]?.f||'').replace(/[\s$]/g,'').toUpperCase()
      const range=f.match(/^SUM\(([A-Z]+)(\d+):([A-Z]+)(\d+)\)$/)
      return range&&range[1]===c&&+range[2]===start&&+range[4]>=start?{to:range[3],end:+range[4]}:null
    }
    if((at('K1','지출품의서')||at('K2','품의서'))&&
       (same({A1:'문서번호',A3:'작성일자'})||same({A2:'문서번호',A4:'작성일자'}))){
      const title=make('품의서 · 제목',['F'],['F'])
      for(const r of [10,12])if(value('A',r)==='제목')title(r)
      if(same({C20:'구분',K20:'금액',W20:'비고'})){
        make('지출품의서 · 금액',['C','K','W'],['K'])(22)
      }
      if(same({B18:'일시',B19:'장소',B20:'의안'})){
        const add=make('품의서 · 일시·장소·의안',['F'],['F'])
        for(const r of [18,19,20])add(r)
      }
      return groups
    }
    // Reimbursements have one or two header rows, individual expense
    // totals, or one merged amount column. Do not offer category legends.
    for(const h of [14,17]){
      if(value('A',h)!=='월'||value('B',h)!=='일')continue
      const single=value('E',h)==='거래처명'&&value('C',h)==='항목명'&&value('I',h)==='금액'
      const multi=value('C',h)==='거래처명'&&value('E',h)==='교통비'
      if(!single&&!multi)continue
      const split=multi&&value('F',h+1)==='금액'&&value('H',h+1)==='금액'
      const start=h+(split?2:1)
      for(let t=start+1;t<=Math.min(last,start+40);t++){
        if(value('C',t)!=='합계금액')continue
        const keys=[...(single?'I':split?'FHIJK':'EFGHIJ')].filter(c=>{
          const sum=vertical(c,t,start)
          return sum?.end===t-1&&(sum.to===c||single&&['L','M'].includes(sum.to))
        })
        if(!keys.length)break
        const add=make('청구·정산 내역',[...(single?'ABE':'ABC'),...keys],keys)
        for(let r=start;r<t;r++)add(r)
        return groups
      }
    }
    // Only literal cells in the upper item area. Protect the VAT amount in
    // linked copies and leave all registration and payment fields untouched.
    if((at('A2','세금계산서')||at('A2','계산서'))&&same({C15:'품목',I15:'규격',L15:'수량',O15:'단가',T15:'공급가액',A20:'합계금액'})){
      const fields=['C','I','L','O','T']
      if(at('Z15','세액'))fields.push('Z')
      const add=make('계산서 · 품목',fields,fields)
      for(let r=16;r<=19;r++)add(r)
      return groups
    }
    if(same({C15:'품명',F15:'수량',H15:'단가',J15:'금액',Q15:'품명',A28:'합계'})){
      const add=make('영수증 · 품명·수량·단가',['C','F','H'],['C','F','H'])
      for(let r=16;r<=27;r++)if(ws['J'+r]?.f)add(r)
      return groups
    }
    // These import forms put the SUM above the detail rows. The formula
    // may extend to row 20984, well past the prepared XLS records.
    if(at('A11','합계')){
      for(const [count,cost,tax,item] of [['F','G','H','K'],['E','F','G','J']]){
        if(value(count,10)!=='매수'||value(cost,10)!=='공급가액'||value(tax,10)!=='부가세'||value(item,10)!=='품명')continue
        const sums=[count,cost,tax].map(c=>vertical(c,11,12))
        if(!sums.every((s,i)=>s&&s.to===[count,cost,tax][i]))continue
        const end=Math.min(last,...sums.map(s=>s.end))
        const add=make('세금계산서 · 매수·공급가액·부가세',[count,cost,tax,item],[cost,tax,count])
        for(let r=12;r<=end;r++)add(r)
        return groups
      }
    }
    // Blank payroll attachments: do not surface any identity, registration,
    // recipient or linked taxpayer fields from the surrounding table.
    const donation=same({A12:'기부자',H12:'건수',I12:'금액',E15:'합계'})
    const medical=same({A12:'대상자',E12:'지급처',H12:'지급내역',H13:'건수',I13:'금액',E15:'합계'})
    if(donation||medical){
      const add=make((donation?'기부금':'의료비')+' · 건수·금액',['H','I'],['I','H'])
      const end=Math.min(last,vertical('I',15,16)?.end||238)
      for(let r=16;r<=end;r++){
        if(!['z','n'].includes(ws['I'+r]?.t)||!['z','n'].includes(ws['H'+r]?.t))continue
        add(r)
      }
    }
    return groups
  }
  self.VoucherBlocks={detect}
})()
