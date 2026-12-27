// Only existing, demonstrably related data cells are offered as inputs.
// Title pages, exports without records, formula-only reports and prose are
// kept in a separate index. A visible title is never an empty record.
;(()=>{
  'use strict'
  const {decode_cell,encode_col,decode_col}=XLSX.utils
  const cleaned=v=>String(v??'').normalize('NFKC').replace(/\s/g,'')
  const footer=/^(?:총합계|총액|총계|계|누적|누계|소계|계속|합계|전월이월|이월액|차월이월|잔액|일계|월계|합계금액)(?:\([^)]*\)|[:：])?$/
  const dates=/^(?:사용|승인|발급|거래|매입|출금|입금|매출|지출|납부|발생|수납|작성|청구|계약|지급|근무|정산|입사|결제|퇴사|신청|취득|등록|발행)?(?:일자|일시|날짜|일|년월일|연월일|거래일자)$/
  const measures=/^(?:금액|공급가액?|부가세(?:액)?|소득세|청구액|총액|공급금액|수량|단가|입금|출금|차변|대변|입금액|출금액|수입|지출|현금|공제|세액|과세표준|계약금|관리비|납부액|전기료|수도료|수당|카드|매출액|매입액|지급액|사용량|이자|보험료|사용일수|이용금액|(?:[가-힣]{1,8})금액|[가-힣]{0,5}검침(?:량|수|값)?)(?:\(원\))?$/
  const subjects=/^(?:(?:가맹점|거래처|사업장|공급자|수취인|점포|상호|업체|지급처|신청인|거래상대방|품목|상품|상가|부서|대상|항목)(?:명|명칭)?|성명|이름|과목|호수|호실|사용처|사용부서|품명|주소지|계정과목|적요|내용|내역|구분|용도|비목|명칭|항목|근무자|비고|사용내역|상호명|종류|대상자|기준|설명|종목|세목|항목명|거래내용)$/
  const sensitive=/주민|개인번호|카드번호|사업자|계좌|법인번호|전화|연락처|등록번호|비밀번호|인증|아이디|여권|외국인|주소|이메일|생년월일/
  const named=/현황|내역|명부|정산|장부|결의|부과|영수|근무|급여|공사|사용|통장|거래|검침|발급|작성|납부|대장|재산|세금|카드|매출|매입|보고|인건비|기록|명세|일지|목록|계산|지출|통계|안내|지급|계약|신청|확인|자금|퇴직|업무/
  const caption=(text,kind)=>{
    if(/검침/.test(text)&&/사용/.test(text))return '전기 사용량 · 검침'
    if(/카드번호|사용가맹점|가맹점번호/.test(text))return '카드 사용내역'
    if(/차변/.test(text)&&/대변/.test(text))return '차변 · 대변'
    if(/매출세금|매입세금|공급가|부가세/.test(text))return '공급가액 · 세액'
    if(/이자금액|이자비용/.test(text))return '이자 내역'
    if(/관리비|전기료|수도료/.test(text))return '관리비 부과 내역'
    if(/거래일|입금액|출금액/.test(text))return '거래 내역'
    if(/공사/.test(text))return '공사 내역'
    return ({card:'카드 사용내역',sales:'매입·매출 내역',expense:'지출내역',bank:'통장 거래내역',cash:'현금 내역'})[kind]||'세부 내역'
  }
  function inspect(ctx){
    const {ws,first,last}=ctx,table=new Map()
    let budget=200000
    for(const a in ws){
      if(a[0]==='!'||!/^[A-Z]{1,3}[1-9]\d{0,6}$/.test(a))continue
      const v=ws[a]
      if(!v||v.t==='z'||v.t==='e'||!v.f&&!v.F&&(v.v==null||v.v===''))continue
      if(--budget<0)break
      const p=decode_cell(a),r=p.r+1
      if(r<first||r>last||ws['!rows']?.[p.r]?.hidden||ws['!cols']?.[p.c]?.hidden)continue
      const text=typeof v.v==='string'?cleaned(v.v.slice(0,100)):''
      if(!table.has(r))table.set(r,[])
      table.get(r).push({r,c:encode_col(p.c),i:p.c,text,num:v.t==='n',formula:!!(v.f||v.F),a})
    }
    const rows=[...table.values()].sort((a,b)=>a[0].r-b[0].r)
    for(const row of rows)row.sort((a,b)=>a.i-b.i)
    return {table,rows}
  }
  // Accumulate one logical table. Different row styles can legitimately
  // have different writable columns. Never widen a shape around a formula.
  function collect(ctx,title,date,labels=[]){
    const before=ctx.groups.length,add=ctx.block(title,date)
    return (r,columns,keys,focus)=>{
      if(!keys.length)return
      add(r,columns,keys,focus)
      for(let i=before;i<ctx.groups.length;i++){
        const g=ctx.groups[i]
        if(!g.labelColumns){g.labelColumns=labels;g.method='layout'}
      }
    }
  }
  // Older accounting imports use [length] suffixes and no sample data.
  // Follow real, formatted record cells only. Never manufacture a row in
  // a header-only XLS or suggest identifiers as editable business fields.
  function templates(ctx){
    const {ws,value,first,last}=ctx
    const title=c=>value(c,1).replace(/\[\d+\]$/,'')
    if(first!==1||last<3)return
    // The same field can occur once for each side of a printed form.
    // Keep its column boundaries and the wording used on the paper.
    if(value('A',5)==='등록번호'&&value('D',5)==='등록번호'&&value('B',5)==='성명'&&value('E',5)==='성명'&&value('C',5)==='비고'&&value('F',5)==='비고'){
      for(const [name,note] of ['BC','EF']){
        const add=collect(ctx,'성명 · 비고 ('+name+'열)')
        for(let r=6;r<=last&&ws[name+r]&&ws[note+r];r++)if(!footer.test(value(name,r)))add(r,[name,note],[name],name)
      }
      return
    }
    if(value('B',3)==='기준년도'&&value('E',3)==='비교년도'&&value('C',4)==='사용량'&&value('F',4)==='사용량'&&value('J',3).includes('수도')){
      for(const [date,amt,cost] of ['BCD','EFG']){
        const add=collect(ctx,value(date,3)+' · 사용량·사용요금',date,['A'])
        for(let r=5;r<=last&&/^\d+$/.test(value('A',r));r++)if(ws[amt+r]&&ws[cost+r])add(r,[date,amt,cost],[amt,cost],amt)
      }
      return
    }
    if(value('A',3)==='구분'&&value('B',3)==='오류신고'&&value('C',3)==='수정신고'&&value('D',3)==='환급'&&value('E',3)==='징수'){
      const add=collect(ctx,'수정신고 · 환급·징수',undefined,['A'])
      for(let r=4;r<=last&&value('A',r)&&!footer.test(value('A',r));r++){
        const cols=[...'BCDE'].filter(c=>ws[c+r])
        if(cols.length>=2)add(r,cols,cols,cols[0])
      }
      return
    }
    let spec
    if(title('C')==='통화코드'&&title('D')==='환율'&&title('E')==='외화금액'&&title('F')==='원화금액')spec=['환율 · 외화금액·원화금액','BCDE']
    if(title('A')==='거래처코드'){
      const map={
        매출카드사:['매출카드사 · 수수료','BD'],
        매입카드사:['매입카드사 · 사용한도','BDE'],
        금융기관명:['금융기관 · 예금종류','BDE'],
        정기적금명:['정기적금 · 불입액','BDEFGHI'],
        정기예금명:['정기예금 · 만기수령액','BDEFGH'],
        거래처명:['거래처 · 업태 · 종목','BGH']
      }
      if(Object.hasOwn(map,title('B'))&&/번호|코드/.test(title('C')))spec=map[title('B')]
      if(title('B')==='자산구분'&&title('C')==='품목코드'&&/단가금액/.test(title('F')))spec=['품목 · 단가','BCFG']
    }
    if(title('A')==='탭구분'&&title('C')==='물품명'&&/단가/.test(title('N')))spec=['물품명 · 규격','CD']
    if(title('C')==='액면금액'&&title('H')==='이자율'&&/채권/.test(title('A')))spec=['채권 · 액면금액','ABCFGH']
    if(!spec)return
    const [label,letters]=spec
    const cols=[...letters].filter(c=>title(c)&&!sensitive.test(title(c)))
    const add=collect(ctx,label)
    for(let r=2;r<=last;r++){
      const fields=cols.filter(c=>ws[c+r]&&ctx.writable(c,r))
      if(fields.length<2||cols.some(c=>footer.test(value(c,r))))continue
      add(r,fields,fields,fields[0])
    }
  }
  function patterns(ctx,table,rows){
    const {ws,kind,value,last,groups}=ctx
    const sum=(r,c)=>/^(?:SUM|SUBTOTAL)\(/i.test(ws[c+r]?.f||'')
    // Two independent tables share some old bank exports. The right half
    // mirrors the left with formulas; only the left is an entry list.
    if(/입금/.test(value('A',1))&&/출금/.test(value('C',1))&&value('D',1)==='적요'&&/정산/.test(value('N',1))){
      const add=collect(ctx,'통장 입출금 · 정산','A',['D'])
      for(const [x] of rows)if(x.r>1&&value('A',x.r)&&!sum(x.r,'B'))
        add(x.r,['B','C','G','K','L','M','N'],['B','C'],'B')
      if(groups.length)return
    }
    let scans=0
    for(const header of rows){
      const h=header[0].r
      if(h>500||scans>=40||groups.length>=40)break
      const fields=header.filter(x=>x.text&&!x.formula&&x.text.length<33)
      if(fields.length<2||fields.length<header.length*.55)continue
      const title=fields.map(x=>x.text).join(' ')
      const meter=/검침/.test(title)&&/사용/.test(title)&&/검침/.test(value('B',h))&&/검침/.test(value('C',h))
      const card=/카드번호/.test(title)&&/가맹점/.test(title)
      const debit=/차변/.test(title)&&/대변/.test(title)
      const date=fields.find(x=>dates.test(x.text))?.c
      const desc=fields.filter(x=>subjects.test(x.text)&&!sensitive.test(x.text)).map(x=>x.c)
      let keys=fields.filter(x=>measures.test(x.text)).map(x=>x.c)
      if(meter)keys=['B','C']
      if(card)keys=fields.filter(x=>/거래금액|사용금액|청구금액|이용금액|승인금액/.test(x.text)).map(x=>x.c)
      if(!keys.length||!date&&!desc.length&&!debit&&!meter&&!card)continue
      if(footer.test(fields[0].text))continue
      const labelCols=meter?['A']:desc.slice(0,2)
      const add=collect(ctx,caption(title,kind),date,labelCols)
      const inputs=[...new Set([...(date?[date]:[]),...desc,...keys])]
      scans++
      for(let r=h+1;r<=Math.min(last,h+10000);r++){
        const line=table.get(r)
        if(!line){
          if(!table.has(r+1))break
          continue
        }
        if(line.slice(0,3).some(x=>footer.test(x.text))||line.filter(x=>subjects.test(x.text)||measures.test(x.text)||dates.test(x.text)).length>=3)break
        if(keys.some(c=>sum(r,c))&&!debit)break
        const actual=keys.filter(c=>{
          const v=ws[c+r]
          return v&&!v.f&&!v.F&&(v.t==='n'||/^[-+]?[\d,]+(?:\.\d+)?(?:원)?$/.test(value(c,r)))
        })
        if(!actual.length)continue
        if(!meter&&!debit&&!card&&!date&&!desc.some(c=>value(c,r)))continue
        add(r,inputs,keys,actual[0])
      }
    }
    if(groups.length)return
    // Repeated row-wise sums are reliable boundaries for changing month
    // columns even if all twelve headings are formatted date serials.
    const sums=new Map()
    for(const row of rows){
      const {r}=row[0]
      if(footer.test(row[0].text))continue
      for(const x of row)if(x.formula){
        const m=cleaned(ws[x.a]?.f).replace(/\$/g,'').match(/^SUM\(([A-Z]+)(\d+):([A-Z]+)(\d+)\)$/i)
        if(!m||+m[2]!==r||+m[4]!==r)continue
        const start=decode_col(m[1]),end=decode_col(m[3])
        if(start>=end||end>=x.i||end-start>=60)continue
        const cells=row.filter(y=>y.num&&!y.formula&&y.i>=start&&y.i<=end)
        if(!cells.length)continue
        const tag=m[1]+'-'+m[3]
        if(!sums.has(tag))sums.set(tag,[])
        sums.get(tag).push({r,cols:cells.map(y=>y.c)})
      }
    }
    for(const [name,records] of sums)if(records.length>=2){
      const add=collect(ctx,'항목별 금액 · '+name,undefined,['A'])
      for(const {r,cols} of records)add(r,cols,cols,cols[0])
    }
  }
  function records(ctx){
    const {ws,last,value}=ctx
    const match=(r,cols,...titles)=>titles.every((v,i)=>value(cols[i],r)===v)
    function source(title,cols,keys,first,labels,date,accept,limit=last){
      const add=collect(ctx,title,date,[...labels])
      for(let r=first;r<=limit;r++){
        if([...labels].some(c=>footer.test(value(c,r)))||!accept(r))continue
        const inputs=[...cols].filter(c=>ws[c+r]&&ctx.writable(c,r))
        const valid=[...keys].filter(c=>inputs.includes(c))
        if(valid.length)add(r,inputs,valid,valid[0])
      }
    }
    const numeric=cols=>r=>[...cols].some(c=>ws[c+r]?.t==='n'&&!ws[c+r].f&&!ws[c+r].F)
    if(match(10,'ABEFI','월','일','매수','공급가액','품명')&&value('A',11)==='합계'&&/^(매출|사용)과목$/.test(value('G',10))){
      const end=String(ws.F11?.f||'').replace(/[\s$]/g,'').match(/^SUM\(F12:F(\d+)\)$/i)
      if(end)source('계산서 · 매수·공급가액','ABEFGI','FE',12,'C',null,r=>!!ws['F'+r],Math.min(last,+end[1]))
    }else if(match(2,'BCE','총개월수','월발생금액','비고')){
      source('월 발생금액','CE','C',3,'AB',null,numeric('C'))
    }else if(match(3,'BDF','업무취사','업무중앙난방','금액')&&match(4,'CE','금액','금액')){
      source('업무취사 · 사용량·금액','BC','BC',5,'A',null,numeric('BC'))
      source('업무중앙난방 · 사용량·금액','DE','DE',5,'A',null,numeric('DE'))
    }else if(match(3,'ABDEG','은행','대출금액','이율','이자금액','납입일')){
      source('대출금액 · 이율 · 이자금액','BCDEFG','BE',4,'A','G',numeric('BE'))
    }else if(match(2,'AB','월','구분')&&['C','D'].every(c=>/사용량/.test(value(c,2)))&&['F','H'].every(c=>/전기요금/.test(value(c,2)))){
      for(const [usage,bill] of ['CF','DH'])source(value(usage,2)+' · 전기요금',usage+bill,usage+bill,3,'AB',null,numeric(usage+bill))
    }else if(match(3,'CD','호수','면적')&&match(4,'DE','전용면적','공용면적')){
      source('전용면적 · 공용면적','DE','DE',5,'C',null,numeric('DE'))
    }else if(match(3,'ABCF','층별','호별','면적','용도')&&match(4,'CD','전용면적','공용면적')){
      source('전용면적 · 공용면적','CD','CD',5,'AB',null,numeric('CD'))
    }else if(match(2,'ABDEFG','년도','부서명','이름','시작일','종료일','구분')){
      source('시작일 · 종료일 · 구분','EFG','EF',3,'BD','E',r=>!!value('E',r)&&value('E',r)!=='시작일')
    }else if(match(4,'EGHI','세금제외전','수익률','인당간병비','인원')){
      source('간병비 수입 · 인당 간병비','DEHI','DH',5,'C',null,numeric('DH'))
    }else if(value('A',1)==='과목'&&match(2,'BE','금액','금액')&&['D','G'].every(c=>/^비율(?:\(%\))?$/.test(value(c,2)))){
      source('과목별 금액','BE','BE',3,'A',null,numeric('BE'))
    }else if(match(3,'BDE','구분','차변','대변')){
      source('차변 · 대변','DE','DE',4,'BC',null,numeric('DE'))
    }else if(/공사.*내역/.test(value('A',1))&&/^금액(?:\(노무비.*재료비.*경비\))?$/.test(value('B',4))&&value('C',4)==='비고'){
      source('공사 내역 · 금액','BC','B',5,'A',null,numeric('B'))
    }else if(match(2,'BCD','성명','제외월','비고')){
      source('제외월 · 비고','CD','C',3,'B',null,r=>!!value('B',r)&&value('B',r)!=='성명')
    }
  }
  function series(ctx,rows){
    // A stable repeated record needs a real input column and at least two
    // aligned rows. Do not treat the label column, a running number, or a
    // calculated result as an amount. No insertion or auto-writing here.
    const {groups,value,ws}=ctx,lines=new Map()
    const forbidden=new Set()
    let serial=false
    for(const row of rows){
      const first=row[0]
      if(first.r<=10)for(const x of row)if(sensitive.test(x.text))forbidden.add(x.c)
      if(first.r<=10&&/^(?:순번|번호|No\.?|연번)$/i.test(first.text))serial=true
      if(row.length<2||footer.test(first.text)||row.slice(0,3).some(x=>footer.test(x.text)))continue
      const nums=row.filter(x=>x.num&&!x.formula&&!forbidden.has(x.c)&&(!serial||x!==first)&&
        !XLSX.SSF.is_date(ws[x.a].z||'')&&Math.abs(ws[x.a].v)<1e12)
      if(!nums.length)continue
      const descriptor=row.find(x=>x.text&&!x.formula&&!forbidden.has(x.c)&&!sensitive.test(x.text))
      if(!descriptor&&nums.length<2)continue
      const key=[descriptor?.c||'',nums[0].c].join('|')
      if(!lines.has(key))lines.set(key,[])
      lines.get(key).push({r:first.r,descriptor,cols:nums.slice(0,32).map(x=>x.c)})
    }
    for(const list of lines.values()){
      if(groups.length>=16)break
      if(list.length<2||!list.some((x,i)=>i&&x.r-list[i-1].r<=4))continue
      const common=list[0].cols.filter(c=>list.every(x=>x.cols.includes(c)))
      if(!common.length)continue
      const {descriptor}=list[0]
      const add=ctx.block('반복 자료 · '+common[0]+'열'),before=groups.length
      for(const entry of list)add(entry.r,common,common,common[0])
      for(const g of groups.slice(before)){
        // Repetition alone does not prove that a number is a business
        // input. Offer row navigation only, without a new record action.
        g.method='index'
        g.readOnly=true
        if(descriptor)g.labelColumns=[descriptor.c]
      }
    }
  }
  function index(ctx,rows){
    // Reference material is searchable but has no proposed input cells.
    const {groups,ws}=ctx
    const points=[],columns=rows.find(row=>row.length>=3&&row.filter(x=>x.text&&!x.formula).length>=row.length*.8&&
      row.filter(x=>subjects.test(x.text)||measures.test(x.text)||dates.test(x.text)||sensitive.test(x.text)||named.test(x.text)).length>=2)
    const headings=columns&&rows.filter(row=>row[0].r>columns[0].r&&!row.some(x=>footer.test(x.text))).length<=1
    if(headings){
      for(const x of columns)if(x.text&&!x.formula)points.push(x.a)
    }else{
      for(const row of rows){
        const label=row.find(x=>x.text&&!x.formula&&(named.test(x.text)||x.text.length>1))||row[0]
        if(label)points.push(label.a)
      }
    }
    if(!points.length)return
    const formulas=rows.some(row=>row.some(x=>x.formula))
    const isList=!headings&&rows.length>2&&rows.filter(r=>r.length>1).length>=rows.length*.6
    const title=headings?'양식 열 제목':formulas?'계산서·집계표':isList?'자료 목록':'문서 목차'
    groups.push({title,role:'outline',inferred:true,readOnly:true,method:headings?'columns':'index',points,
      rows:[],inputs:[],keys:[]})
  }
  function detect(ctx){
    const {table,rows}=inspect(ctx)
    if(!rows.length)return
    records(ctx)
    if(!ctx.groups.length)templates(ctx)
    if(!ctx.groups.length)patterns(ctx,table,rows)
    if(!ctx.groups.length)series(ctx,rows)
    if(!ctx.groups.length)index(ctx,rows)
  }
  function reference(ws){
    const groups=[]
    if(ws?.['!ref'])index({ws,groups},inspect({ws,first:1,last:10000}).rows)
    return groups
  }
  self.FormPatterns={detect,reference}
})()
