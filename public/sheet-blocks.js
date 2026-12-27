// Local navigation hints only. Never use an inferred block to erase, copy,
// collapse or insert physical rows. A blank key is not a blank record.
;(()=>{
  'use strict'
  const {decode_range,decode_col,encode_col}=XLSX.utils
  const clean=v=>String(v??'').normalize('NFKC').replace(/\s+/g,'').replace(/\(원\)$/,'')
  const total=/^(?:(?:전월|당월|금월|일|월|총|중간|누적|지급|지출|입금|수입|예금|현금|이월|카드|현금수입|병원비)?(?:합계|소계|누계|총계|계|합계금액)|차월이월|전월이월|이월액|잔액이월|계속|비고사항|※.*)$/
  const titles={
    bank:'통장 입출금',receipt:'수납 내역',cash:'현금 수입',deposit:'입금 내역',
    payroll:'급여대장',transfer:'이체 명단',attendance:'근태 내역',staff:'입·퇴사 명단',
    insurance:'보험료 내역',pension:'연금 부담금',tax:'세액 내역',card:'법인카드 사용내역',
    expense:'지출내역',sales:'매입·매출',carePay:'간병비 내역',careWork:'근무 내역',
    feeTotal:'관리비 부과',feeDetail:'점포별 부과'
  }
  const sections=/^(이체 명단|급여 검산|보험료·세금|기본급·수당|기타 공제 항목|상가 지급 항목|가입자별 부담금|입금명부 작성|간병료 지급 검산|원천내역 · 공제와 지급액|개인 근무표 검산|간병비 신고용 산정액|법인카드 사용내역|점포별 부과 항목|전기·수도 사용량과 금액|전기·수도 검침과 단가|항목별 부과 기준)$/
  const dates=/^(?:(?:전표|입금|거래|지출|수납|출금|발행|이용|사용|승인|매출|결제|입사|퇴사|근무|지급|이체|출근|퇴근)?(?:날짜|일|일자|일시)|년월일|연월일|일자별)$/
  const names=/^(?:(?:입금자|입금인|송금인|보낸분|보내신분|성명|이름|사원|직원|가입자|환자|대상자|수취인|예금주|거래처|업체|가맹점|상호|점포)(?:성?명)?(?:\(보호자\))?|적요|품명|내용|(?:사용|이용|거래|지출|수입)?내역)$/
  const amounts=/^(?:수입|지출|입금|출금|금액|거래금액|보내신금액|찾으신금액|맡기신금액|외래정산|중간정산|중도금|퇴원정산|간병비(?:현금)?|[양한]방현금|[가-힣]{1,10}(?:금액|부담금|지급액|급여|급액|수당|입금액|출금액|보험료)|(?:입금|지급|이체|청구|사용|결제|수납|지출|공급가|출금|공제|환급|승인|세|실지급|산정|신고)액|공급가|부가세|세액|소득세|지방소득세|주민세|수량|단가|사용량|기본급|실수령|급여|지급합계|공제합계|공제|지급|일당|간병료|추가금|근무일수|근무시간|출근(?:시간)?|퇴근(?:시간)?|지각|조퇴|연차|건강보험|국민연금|고용보험|장기요양|보험료)$/
  const extra=/^(구분|거래구분|계정과목|비고|은행명?|은행코드|(?:입금|출금|이체)?계좌(?:번호)?|메모|부서명?|직급|직책|직종|사번|사원번호|카드번호|승인번호|증빙|증빙여부|병실|입금자1|사용부서)$/
  const typed=v=>amounts.test(v)?'entry':names.test(v)?'name':dates.test(v)?'date':extra.test(v)?'extra':''
  const limit=10000
  function detect(wb,model,code,kind){
    if(Array.isArray(model.rowGroups)&&(model.rowGroups.length||model.copyTo||!wb))return model.rowGroups
    const sheet=model.sheet,ws=wb.Sheets[sheet],i=wb.SheetNames.indexOf(sheet)
    if(!ws?.['!ref']||ws['!protect']||i<0||wb.Workbook?.Sheets?.[i]?.Hidden)return []
    if(kind==='manual'){
      // Respect the existing calendar pairing rules, including its stop at
      // the payment table. A checkbox is a task status, not a blank amount.
      const pairs=self.ManualReader?.read({SheetNames:[sheet],Sheets:{[sheet]:ws}})?.rows||[]
      if(!pairs.length)return []
      return [{role:'checklist',inferred:true,title:pairs[0].kind==='annual'?'연간 업무':'인수인계 업무',
        pairs,rows:pairs.map(p=>+p.addr.slice(1)),keys:[],inputs:[]}]
    }
    const {s,e}=decode_range(ws['!ref'])
    const first=s.r+1,last=Math.min(first+limit-1,e.r+1,1048576)
    if(!Number.isInteger(first)||first<1||first>last)return []
    const value=(c,r)=>clean(ws[c+r]?.v)
    // Index only the intersection with the search window. Extremely large
    // merges should not allocate a rectangle for every cell of the worksheet.
    const merged=new Map()
    let budget=50000
    for(const m of ws['!merges']||[]){
      const start=Math.max(m.s.r+1,first),end=Math.min(m.e.r+1,last)
      if(end<start)continue
      if((budget-=end-start+1)<0)return []
      for(let r=start;r<=end;r++){
        if(!merged.has(r))merged.set(r,[])
        merged.get(r).push(m)
      }
    }
    function writable(c,r){
      const col=decode_col(c),cell=ws[c+r]
      if(col<s.c||col>e.c||cell?.f||cell?.F||cell?.t==='e'||cell?.t==='b'||ws['!cols']?.[col]?.hidden)return false
      return !merged.get(r)?.some(m=>col>=m.s.c&&col<=m.e.c&&(col!==m.s.c||r!==m.s.r+1))
    }
    const groups=[]
    // Each output group's inputs must be valid for *every* row of that
    // group. Group only within a single source section/header and key shape.
    function block(title,dateColumn,dateOffset=0){
      const shapes=new Map()
      return (r,cols,keys,focus)=>{
        if(r<first||r>last||ws['!rows']?.[r-1]?.hidden)return
        const inputs=cols.filter(c=>writable(c,r))
        keys=keys.filter(c=>inputs.includes(c))
        if(!keys.length)return
        const id=inputs.join(',')+'|'+keys.join(',')
        if(!shapes.has(id)){
          if(groups.length>=48)return
          const group={title,rows:[],keys,inputs,focus:inputs.includes(focus)?focus:keys[0],role:'detail',inferred:true}
          if(dateColumn)Object.assign(group,{dateColumn,dateOffset})
          shapes.set(id,group)
          groups.push(group)
        }
        shapes.get(id).rows.push(r)
      }
    }

    // Room occupancy sheets have one row per measure, one room per
    // column and two measures per day. Exclude other logs to the right.
    if(value('A',2)==='일'&&value('B',2)==='병실'){
      const patient=block('병실별 환자수','A'),care=block('병실별 간병','A',-1)
      const rooms=Array.from({length:33},(_,j)=>encode_col(j+2)).filter(c=>value(c,2))
      for(let r=3;r<Math.min(last,80);r++){
        if(!/^(?:[1-9]|[12]\d|3[01])$/.test(value('A',r))||value('B',r)!=='환자수'||value('B',r+1)!=='간병')continue
        patient(r,rooms,rooms,rooms[0])
        care(r+1,rooms,rooms,rooms[0])
      }
      if(groups.length)return groups
    }
    // Insurance return forms use multiple header rows and duplicate
    // captions for paired plans. Never include identity numbers as inputs.
    if(kind==='insurance'&&value('C',1)==='성명'){
      let header=1
      while(header<8&&value('C',header+1)==='성명')header++
      const cols=Array.from({length:20},(_,j)=>encode_col(j+5)).filter(c=>
        /^(?:전년도보수총액|연간보수총액|근무월수|보험료정산|(?:건강|장기요양)보험\(월수\))$/.test(value(c,header)))
      const add=block('보험료·보수 내역')
      for(let r=header+1;r<=last&&cols.length;r++){
        if(!value('C',r)||total.test(value('C',r))||value('C',r)==='성명')break
        add(r,cols,cols,cols[0])
      }
      if(groups.length)return groups
    }

    // A monthly hospital income line spans two physical rows. A printed
    // deposit date identifies the top row; never offer a new calendar day.
    if(value('A',5)==='입금일'&&value('J',7)==='내역'&&value('K',7)==='금액'&&
       /양방/.test(value('J',6))&&/카드/.test(value('M',6))&&/간병/.test(value('N',5))){
      const top=block('수입내역 · 현금·카드·간병','A'),bottom=block('수입내역 · 계좌','A',-1)
      const others=[...('BCDEFG')].filter(c=>/건강보험|의료급여|건생비|보훈|장애|자보|자동차보험|산재/.test(value(c,5)))
      for(let r=8;r<Math.min(last,100);r++){
        if(!/^(?:\d{5}(?:\.\d+)?|\d{4}[.년/-]?\d\d?[.월/-]?\d\d?일?)$/.test(value('A',r))||value('A',r+1))continue
        top(r,[...others,'J','K','M','N'],[...others,'K','M','N'],'K')
        bottom(r+1,['J','K'],['K'],'K')
      }
      return groups
    }
    // Prefer the form driver's explicit field addresses for structured
    // multi-line payroll, care, tax and fee forms. Do not extrapolate space.
    if(code!=='workbook'&&!model.generic){
      for(const section of model.sections||[]){
        const {title,columns=[],rows=[]}=section
        if(!sections.test(title)&&!(code==='tax'&&columns[0]==='행'&&columns.includes('주민세')))continue
        const datesAt=new Set(),lines=new Map()
        for(const row of rows){
          row.forEach((field,j)=>{
            if(field?.sheet!==sheet||field.locked||field.formula)return
            const m=/^([A-Z]{1,3})([1-9]\d{0,6})$/.exec(field.addr)
            if(!m)return
            const c=m[1],r=+m[2]
            if(dates.test(clean(columns[j])))datesAt.add(c)
            if(!lines.has(r))lines.set(r,new Map())
            lines.get(r).set(c,field.type==='number'||amounts.test(clean(columns[j])))
          })
        }
        const add=block(title,datesAt.size===1?[...datesAt][0]:undefined)
        for(const [r,line] of lines){
          const cols=[...line.keys()],keys=cols.filter(c=>line.get(c))
          add(r,cols,keys.length?keys:cols,cols[0])
        }
      }
      if(groups.length)return groups
    }
    const ctx={wb,ws,model,sheet,kind,code,first,last,value,block,writable,groups}
    const specific=/^(feeTotal|feeDetail)$/.test(kind)?self.FeeBlocks:
      /^(ledger|report|monthly|card)$/.test(kind)?self.BookBlocks:
      /^(payroll|tax|staff|attendance|insurance|transfer|pension|careWork|carePay)$/.test(kind)?self.PeopleBlocks:null
    self.VoucherBlocks?.detect(ctx)
    if(!groups.length&&/^(other|payroll|tax|staff|attendance|sales|expense)$/.test(kind))self.RegisterBlocks?.detect(ctx)
    if(!groups.length)specific?.detect(ctx)
    if(groups.some(g=>!g.readOnly)){
      for(const g of groups)g.method=g.readOnly?'reference':'layout'
      return groups
    }
    // A printable summary can share a sheet with a regular input table.
    const summaries=groups.splice(0)
    for(const g of summaries)g.method='reference'
    // Unknown layouts require both a subject and a measurable field, or a
    // personnel list with entry/exit dates. Stop at the next table or total.
    const cols=Array.from({length:Math.min(64,e.c-s.c+1)},(_,j)=>encode_col(j+s.c))
    const headerEnd=Math.min(last-1,first+255)
    let formulaBudget=100000,rowBudget=limit*2
    for(let h=first;h<=headerEnd&&groups.length<48&&rowBudget>0;h++){
      // Some bank files print two tables side by side. Only navigate
      // inside the independently identifiable patient settlement table.
      let columns=cols
      if(kind==='bank'||kind==='receipt'){
        const pos=cols.findIndex((c,i)=>value(c,h)==='입금일'&&value(cols[i+2],h)==='환자명'&&
          value(cols[i+4],h)==='외래정산'&&value(cols[i+7],h)==='퇴원정산'&&value(cols[i+9],h)==='간병비')
        if(pos>=0)columns=cols.slice(pos,pos+11)
      }
      const fields=columns.flatMap(c=>{
        const label=value(c,h),type=label&&typed(label)
        return type?[{c,label,type}]:[]
      })
      if(fields.length<2||new Set(fields.map(f=>f.label)).size!==fields.length)continue
      const primary=fields.filter(f=>f.type==='name'||f.type==='date')
      let measures=fields.filter(f=>f.type==='entry')
      if(!measures.length&&fields.some(f=>f.type==='name'))measures=fields.filter(f=>/^(입사|퇴사)일/.test(f.label))
      if(!measures.length||!primary.length)continue
      const inputs=fields.map(f=>f.c),keys=measures.map(f=>f.c)
      const expense=fields.some(f=>f.label==='지출일')
      const dateFields=primary.filter(f=>f.type==='date')
      const add=block(expense?'지출내역':titles[kind]||titles[code]||'상세 내역',dateFields.length===1?dateFields[0].c:undefined)
      // A matching footer SUM explicitly bounds otherwise empty input rows.
      // Locate only sums covering this exact header and amount column.
      let end=0
      for(let r=h+2;r<=last&&(formulaBudget-=keys.length)>=0;r++){
        const found=keys.some(c=>ws[c+r]?.f&&clean(ws[c+r].f).toUpperCase().replace(/\$/g,'')===`SUM(${c}${h+1}:${c}${r-1})`)
        if(found){end=r-1;break}
      }
      const from=Math.max(0,cols.indexOf(inputs[0])-1),to=cols.indexOf(inputs.at(-1))
      const span=cols.slice(from,to+1)
      for(let r=h+1;r<=(end||last)&&rowBudget>0;r++,rowBudget--){
        const labels=span.map(c=>value(c,r))
        if(labels.some(t=>total.test(t))||labels.filter(t=>typed(t)).length>=2)break
        if(keys.some(c=>/^(?:SUM|SUBTOTAL)\(\$?[A-Z]+\$?\d+:/i.test(ws[c+r]?.f||'')))break
        if(!end&&!labels.some(Boolean)){
          // A trailing formatted range may run to the end of Excel. It is
          // not evidence for a second table, or for a million blank records.
          if(!inputs.some(c=>ws[c+r])&&!ws['!rows']?.[r-1])break
        }
        if(!end&&labels.filter(Boolean).length===1&&labels.some(t=>/[가-힣a-z]/i.test(t)&&!/^\d+년/.test(t)))break
        add(r,inputs,keys,primary[0].c)
      }
    }
    if(!groups.length&&!summaries.length&&/^(tax|payroll)$/.test(kind)){
      self.WithholdingBlocks?.detect(ctx)
      for(const g of groups)g.method=g.readOnly?'reference':'layout'
    }
    if(!groups.length&&!summaries.length)self.FormPatterns?.detect(ctx)
    groups.push(...summaries)
    return groups
  }
  self.SheetBlocks={detect}
})()
