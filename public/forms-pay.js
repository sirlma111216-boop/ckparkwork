// Runs inside the forms worker. Names and identifiers stay in the parser.
// Amounts always come from the selected books. No rate tables, remittance or filing.
;(() => {
  'use strict'
  const text = v => String(v ?? '').replace(/[\s\u200b]+/g,'')
  const nameOf = v => text(v).normalize('NFC')
  const masked = p => /^[가-힣a-zA-Z]{2,}$/.test(p.name) ? p.name.slice(0,1)+'＊＊' : '—'
  const pad = n => String(n).padStart(2,'0')
  function asDate(v,wb) {
    if (typeof v === 'number' && v > 0 && v <= 100000) {
      return new Date(Date.UTC(1899,11,30)+(Math.floor(v)+(wb.Workbook?.WBProps?.date1904?1462:0))*86400000).toISOString().slice(0,10)
    }
    const m = /^((?:19|20|21)\d\d|\d\d)[.\/년-](\d{1,2})[.\/월-](\d{1,2})(?:일|[.])?$/.exec(text(v)) ||
      /^((?:19|20|21)\d\d)(\d\d)(\d\d)$/.exec(text(v))
    if (!m) return ''
    const y = m[1].length===2 ? 2000 + Number(m[1]) : Number(m[1])
    const d = new Date(Date.UTC(y,+m[2]-1,+m[3])).toISOString().slice(0,10)
    return d===y+'-'+pad(m[2])+'-'+pad(m[3]) ? d : ''
  }
  function asMonth(v) {
    const m = /(?:^|[^\d])((?:19|20|21)\d{2})[년./-](\d{1,2})(?!\d)/.exec(text(v)) ||
      /^((?:19|20|21)\d{2})(\d{2})$/.exec(text(v))
    return m && +m[2]>=1 && +m[2]<=12 ? m[1]+'-'+pad(+m[2]) : ''
  }
  function amount(v) {
    if (typeof v==='number') return Number.isSafeInteger(v) ? v : null
    const n=String(v??'').trim()
    if (!/^[+-]?(?:\d+|\d{1,3}(?:,\d{3})+)(?:원)?$/.test(n)) return null
    const i=Number(n.replace(/[,원]/g,''))
    return Number.isSafeInteger(i) ? i : null
  }
  const fees = ['pension','health','employment','care']
  const labels = {gross:'지급 합계',deduct:'공제 합계',net:'실수령',pension:'국민연금',health:'건강보험',employment:'고용보험',care:'장기요양',tax:'소득세',local:'지방소득세',other:'기타 공제'}
  const totals = ['gross','deduct','net']
  const moneyKeys = [...totals,...fees,'tax','local','other','base','monthly','extra','leavePay','otherGross','food','retirement','altGross','altDeduct','altNet']
  const validName = s => s && !/^(총?합계|총계|계|소계|전체|성명|직원명|이름|사원명|합계\(.+\)|합계\d+명?)$/.test(s)
  // Build current values for input cells. Formula caches cannot be used after
  // an edit on the workbook, even if the dependency is on a different sheet.
  function grid(wb,sheet,ctx) {
    const ws=wb.Sheets[sheet], col=XLSX.utils.encode_col
    const last=XLSX.utils.decode_range(ws['!ref']||'A1').e.r+1
    const modified=!!ctx?.edits?.length
    function get(addr) {
      if(!addr)return
      const c=ws[addr]
      if(c?.t==='e'||(c?.f||c?.F)&&(modified||/#REF!|\[[^[]+\].*!/.test(c.f||'')))return
      return ctx ? ctx.value(sheet,addr) : c?.v
    }
    const at=addr=>text(get(addr))
    function row(r,addr) {
      const item={r,addr,name:nameOf(get(addr.name)),id:at(addr.id),dept:at(addr.dept),
        join:asDate(get(addr.join),wb),leave:asDate(get(addr.leave),wb)}
      for (const k of moneyKeys) if(addr[k]) item[k]=amount(get(addr[k]))
      return item
    }
    return {wb,sheet,ws,last,get,at,row,col,modified}
  }

  // 위하고 급여대장. Each employee occupies three rows, and the footer
  // repeats those rows. Also used by the retirement and withholding forms.
  function wageBook(t) {
    const {sheet,last,at,row,get,ws}=t
    if (!/^(사원번호|사번)$/.test(at('A6'))||!/^성명$/.test(at('B6'))||
      !/지급합계/.test(at('I8'))||!/공제합계/.test(at('O7'))||!/차인지급|실수령/.test(at('O8')))return null
    const book={kind:'payroll',style:'wage',ym:asMonth(at('H1'))||asMonth(at('H3')),sheet,rows:[]}
    const parts={gross:[],deduct:[]}
    for(let offset=0;offset<=2;offset++){
      for(const k of ['gross','deduct']){
        if(k==='deduct'&&offset===2)continue
        const cols=k==='gross'?(offset===2?'CDEFGH':'CDEFGHI'):(offset===1?'JKLMN':'JKLMNO')
        for(const col of cols)parts[k].push([col,offset])
      }
    }
    book.parts=parts
    for(let r=9;r<=Math.min(last,30008);r+=3){
      const addr={id:'A'+r,name:'B'+r,join:'A'+(r+1),leave:'A'+(r+2),dept:'B'+(r+2),
        base:'C'+r,gross:'I'+(r+2),deduct:'O'+(r+1),net:'O'+(r+2)}
      for(const [col,k,re] of [['J','pension',/^국민연금/],['K','health',/^건강보험/],['L','employment',/^고용보험/],
        ['M','care',/요양보험/],['N','tax',/^(근로)?소득세/],['O','local',/^(지방소득세|주민세)/]]) {
        if(re.test(at(col+'6')))addr[k]=col+r
      }
      if(/^기타/.test(at('J7')))addr.other='J'+(r+1)
      const p=row(r,addr)
      if(/^(총?합계|총계|계)/.test(p.id)||/^(총?합계|총계|계)/.test(p.name)){
        book.total=p
        break
      }
      if(!p.id&&!p.name&&totals.every(k=>p[k]==null))continue
      if(!validName(p.name))book.incomplete=true
      p.components={}
      for(const [k,locations] of Object.entries(parts)){
        let sum=0,seen=0,invalid=false
        for(const [col,offset] of locations){
          const a=col+(r+offset),v=get(a),n=amount(v)
          if(n!=null){sum+=n;seen++}
          else if(text(v)||ws[a]?.t==='e'||ws[a]?.f||ws[a]?.F)invalid=true
        }
        p.components[k]={sum:seen&&!invalid&&Number.isSafeInteger(sum)?sum:null,invalid}
      }
      book.rows.push(p)
    }
    if(last>30008&&!book.total)book.incomplete=true
    return book
  }
  self.readWageBook = wb => {
    for(const sheet of wb.SheetNames){
      const book=wageBook(grid(wb,sheet))
      if(book)return book
    }
    return null
  }

  function mallBook(t) {
    const {wb,sheet,ws,at,row}=t
    if (!at('B11').includes('급여내역')||!/^(이름|성명)$/.test(at('B13'))||!at('P14').includes('공제계')||
      !at('Q14').includes('실수령')||!at('M13').includes('국민연금')||!at('N13').includes('고용보험'))return null
    const bound=/COUNTA\(\$?B\$?15:\$?B\$?(\d+)\)/i.exec(ws.B14?.f||'')
    if(!bound || +bound[1]>2000 || +bound[1]<15)return null
    const book={kind:'payroll',style:'mall',sheet,rows:[],ym:asMonth(at('B11'))}
    // Only the duty calendar sometimes carries a month. It is a cross-check,
    // not proof of the month used in the wage calculations.
    const calendar = wb.SheetNames.filter(n=>/야간.*근무|당직/.test(n))
    if(calendar.length===1) book.hint=asMonth(wb.Sheets[calendar[0]]?.A1?.v)
    for(let r=15;r<=+bound[1];r+=2){
      const addr={name:'B'+r,join:'C'+r,leave:'C'+(r+1),gross:'Q'+r,deduct:'P'+(r+1),net:'Q'+(r+1),
        pension:'M'+r,health:'M'+(r+1),employment:'N'+r,care:'N'+(r+1),tax:'L'+r,local:'L'+(r+1),
        base:'D'+r,leavePay:'E'+r,extra:'F'+r,otherGross:'F'+(r+1),food:'G'+r,retirement:'O'+r,other:'P'+r}
      if(at('Y14').includes('급여'))addr.monthly='Y'+r
      if(at('U14').includes('실수령')&&at('T14').includes('공제계')){
        Object.assign(addr,{altGross:'U'+r,altDeduct:'T'+(r+1),altNet:'U'+(r+1)})
      }
      const p=row(r,addr)
      if(validName(p.name))book.rows.push(p)
      else if(totals.some(k=>p[k]))book.incomplete=true
    }
    return book
  }

  const headers={
    id:/^(사번|사원번호|사원코드|직원번호|직원코드)$/,
    name:/^(성명|직원명|사원명|이름|근로자명|근로자성명|가입자명|가입자성명|수취인명?|예금주|받는분)$/,
    dept:/^(부서|부서명|소속)$/, join:/^입사(일자?)?$/, leave:/^퇴사(일자?)?$/,
    bank:/^은행(명|코드)?$/,account:/^(입금|지급|수취)?계좌(번호)?$/,
    gross:/^(지급합계|지급총액|총지급액|총급여액?|과세전지급액)$/,
    deduct:/^(공제합계|공제총액|총공제액?|공제계)$/,
    net:/^(실수령액?|차인지급액?|실지급액?|이체금액|이체액|입금액|입금금액|지급액|송금액)$/,
    base:/^기본급$/,tax:/^(근로)?소득세$/,local:/^(지방소득세|주민세)$/,
    pension:/^국민연금(보험)?(료)?$/,health:/^건강보험료?$/,employment:/^고용보험료?$/,
    care:/^(노인)?(장기)?요양보험료?$/,
    work:/^(근무일자?|일자|근태일자)$/,start:/^출근(시간|시각)?$/,end:/^퇴근(시간|시각)?$/,
    late:/^지각(횟수)?$/,early:/^조퇴(횟수)?$/,annual:/^연차(일수)?$/,
    period:/^(귀속|고지|부과|기준|지급)(월|년월|연월)$/
  }
  const caps={attendance:100000,staff:20000,payroll:10000,transfer:10000,insurance:20000}
  function flatBook(t,kind,ym) {
    const {sheet,last,wb,ws,get,at,row,col}=t
    let fields,top,period=asMonth(sheet)
    for(let r=1;r<=Math.min(last,20);r++){
      const found={},duplicate=new Set()
      for(let i=0;i<64;i++){
        const c=col(i),v=at(c+r)
        if(!v)continue
        if(i<8)period ||= asMonth(v)
        const header=v.replace(/\(?원\)?$/,'').replace(/^\(?(본인|근로자|개인)(부담금?)?\)?/,'')
          .replace(/\(?(본인|근로자|개인)(부담금?)?\)?$/,'')
        for(const k of Object.keys(headers))if(headers[k].test(header)){
          if(found[k])duplicate.add(k)
          else found[k]=c
          break
        }
      }
      for(const k of duplicate)delete found[k]
      if(!found.name&&!found.id)continue
      if(kind==='transfer' && found.bank && found.account && found.net && found.name ||
        kind==='payroll' && found.gross && found.deduct && found.net && found.name ||
        kind==='staff' && (found.join||found.leave) ||
        kind==='attendance' && (found.work&&found.start||found.late&&found.early) ||
        kind==='insurance' && fees.some(k=>found[k])){
        fields=found; top=r; break
      }
    }
    if(!fields)return null
    const book={kind,style:'flat',sheet,ym:period,rows:[],fields}
    const seen=new Map(),cap=caps[kind]+top
    if(last>cap)book.incomplete=true
    for(let r=top+1;r<=Math.min(last,cap);r++){
      const a=k=>fields[k]?fields[k]+r:''
      const name=at(a('name')),id=at(a('id'))
      const total=fields.net && /^(SUBTOTAL|SUM)\(/i.test(ws[a('net')]?.f||'')
      if(total||/^(총?합계|총계|계$|소계$)/.test(name)||/^(총?합계|총계|계$)/.test(id)){
        if(kind==='transfer'||kind==='payroll')break
        continue
      }
      if(!name&&!id){
        if((kind==='transfer'||kind==='payroll') && (at(a('account'))||amount(get(a('net')))))book.incomplete=true
        continue
      }
      if(name&&!validName(name))continue
      if(fields.period){
        const p=asMonth(at(a('period')))||asDate(get(a('period')),wb).slice(0,7)
        if(p!==ym){ book.skipped=true;continue }
        book.ym=ym
      }
      if(kind==='attendance'&&fields.work){
        const date=asDate(get(a('work')),wb)
        if(date.slice(0,7)!==ym){ book.skipped=true;continue }
        book.ym=ym
        const key=JSON.stringify([id,name,at(a('dept'))])
        if(!seen.has(key)){
          const p={id,name,r,days:new Set(),punches:new Set(),missing:0}
          seen.set(key,p);book.rows.push(p)
        }
        const p=seen.get(key)
        const punch=v=>typeof v==='number'?v>0:/^\d{1,2}:\d\d/.test(text(v))
        if(p.days.has(date))p.repeated=true
        p.days.add(date)
        const entered=punch(get(a('start'))),exited=punch(get(a('end')))
        if(entered)p.punches.add(date)
        if(fields.end && entered!==exited)p.missing++
        continue
      }
      const addr=Object.fromEntries(Object.keys(fields).map(k=>[k,a(k)]))
      const p=row(r,addr)
      if(kind==='transfer'){
        p.bank=at(addr.bank)
        p.dest=at(addr.account).replace(/-/g,'')
        p.accountOK=/^\d{5,20}$/.test(p.dest)&&!(typeof get(addr.account)==='number'&&p.dest.length>15)
      }
      if(kind==='staff'&&!p.join&&!p.leave)continue
      if(kind==='attendance')for(const k of ['late','early','annual'])p[k]=amount(get(addr[k]))
      book.rows.push(p)
    }
    return book
  }

  function parse(wb,kind,ym,ctx) {
    const sheets=ctx?.sheet?[ctx.sheet]:wb.SheetNames
    for (const sheet of sheets) {
      if(!wb.Sheets[sheet])continue
      const t=grid(wb,sheet,ctx)
      const book=kind==='payroll' ? wageBook(t)||mallBook(t)||flatBook(t,kind,ym) : flatBook(t,kind,ym)
      if(book)return book
    }
    return null
  }


  function staffBook(wb,ym) {
    const names=wb.SheetNames.filter(n=>/^(입사자|퇴사자)\(전체\)$/.test(text(n)))
    if(!names.length)return parse(wb,'staff',ym)
    const rows=new Map()
    let incomplete=false
    for(const sheet of names){
      const b=flatBook(grid(wb,sheet),'staff',ym)
      if(!b)continue
      incomplete ||= b.incomplete
      for(const p of b.rows){
        const key=JSON.stringify([p.id,p.name,p.join||p.leave])
        const q=rows.get(key)
        if(q && (p.leave&&q.leave&&p.leave!==q.leave || p.id&&q.id&&p.id!==q.id))q.repeated=true
        else if(!q||p.leave)rows.set(key,p)
      }
    }
    return {kind:'staff',style:'staff',ym:'',rows:[...rows.values()],incomplete}
  }
  function group(rows,fn) {
    const map=new Map()
    for(const p of rows){
      const k=fn(p)
      if(!k)continue
      if(!map.has(k))map.set(k,[])
      map.get(k).push(p)
    }
    return map
  }
  function prepare(b) {
    b.ids=group(b.rows,p=>p.id)
    b.names=group(b.rows,p=>p.name)
    b.accounts=group(b.rows,p=>p.bank&&p.dest&&p.bank+'-'+p.dest)
    return b
  }
  // Never use an amount to decide which person is a match. An exact unique
  // name alone is a comparison candidate, not authority to fill in a cell.
  function match(a,p,b) {
    const hit=(q,strong,why)=>({q,strong,why})
    if(p.id && a.ids.get(p.id)?.length>1)return hit(null,false,'대상 사번 중복')
    if(p.id && b.ids.has(p.id)){
      const found=b.ids.get(p.id)
      if(found.length!==1||found[0].repeated)return hit(null,false,'참고 사번 중복')
      const q=found[0]
      if(q.name&&p.name&&q.name!==p.name)return hit(null,false,'사번 일치 · 성명 다름')
      if(q.join&&p.join&&q.join!==p.join)return hit(null,false,'사번 일치 · 입사일 다름')
      return hit(q,true,'사번 일치')
    }
    const found=b.names.get(p.name)||[]
    if(!found.length)return hit(null,false,'참고 명단에 없음')
    const same=found.filter(q=>q.join&&q.join===p.join)
    if(same.length===1&&!same[0].repeated&&a.names.get(p.name)?.filter(q=>q.join===p.join).length===1){
      if(p.id&&same[0].id&&p.id!==same[0].id)return hit(null,false,'사번 다름')
      return hit(same[0],true,'성명·입사일 일치')
    }
    if(found.length!==1||a.names.get(p.name)?.length!==1||found[0].repeated)return hit(null,false,'동명이인·중복 확인')
    const q=found[0]
    if(p.id&&q.id&&p.id!==q.id)return hit(null,false,'사번 다름')
    if(p.join&&q.join&&p.join!==q.join)return hit(null,false,'입사일 다름')
    return hit(q,false,'성명 후보')
  }
  const totalOf=(rows,k)=>{
    if(!rows.length||rows.some(p=>p[k]==null))return null
    const sum=rows.reduce((n,p)=>n+p[k],0)
    return Number.isSafeInteger(sum)?sum:null
  }
  const show=n=>n??'—'
  const consistent=p=>!p.components||['gross','deduct'].every(k=>!p.components[k].invalid&&
    (p.components[k].sum==null||p.components[k].sum===p[k]))
  const correct=p=>totals.every(k=>p[k]!=null)&&p.gross-p.deduct===p.net&&consistent(p)
  const showSum=(b,k)=>b.incomplete?null:totalOf(b.rows,k)
  const queue=(sections,title,description,columns,rows)=>{
    if(rows.length)sections.push({title,description,columns,rows})
  }
  const titles={payroll:'급여대장',transfer:'이체 명단',staff:'입퇴사',attendance:'근태',insurance:'보험료'}
  function driver(ctx,kind) {
    const {wb,ym,sources={}}=ctx,tx=kind==='transfer'
    const notes=[],issues=[],sections=[],stats=[]
    const book=parse(wb,kind,ym,ctx)
    if(!book){
      const sheet=ctx.sheet||wb.SheetNames[0]
      issues.push(tx?'은행명·성명·계좌번호·지급액 열이 있는 이체 시트를 선택하세요.':
        '위하고 급여대장, 상가 월급여내역 또는 성명·지급 합계·공제 합계·실수령액이 표시된 시트를 선택하세요.')
      return {sheet,notes,issues,stats,sections}
    }
    const {sheet,rows,style}=prepare(book)
    const ws=wb.Sheets[sheet],modified=!!ctx.edits?.length
    const stale=modified&&rows.some(p=>Object.values(p.addr).some(a=>ws[a]?.f||ws[a]?.F))
    const mismatch=b=>!!((b.ym||b.hint)&&(b.ym||b.hint)!==ym)
    if(mismatch(book))issues.push('선택한 '+ym+'과 양식에 표시된 '+(book.ym||book.hint)+'이 달라 참고자료 연결과 제안을 중지했습니다.')
    else if(!book.ym)notes.push((book.hint?'당직표의 '+book.hint+'을 확인했습니다. ':'')+'양식의 귀속월이 불명확해 '+ym+' 자료인지 직접 확인하세요. 자동 금액 제안은 보류합니다.')
    if(!rows.length)issues.push('분석할 직원 행이 없습니다. 급여 또는 이체 명단이 있는 원본을 선택하세요.')
    if(book.incomplete)issues.push('이름이 비어 있거나 범위를 벗어난 자료가 있습니다. 원본의 누락 행을 확인하세요.')
    if(stale)issues.push('수정된 자료의 수식 결과는 합계와 대조에서 제외했습니다. Excel에서 재계산하고 저장한 뒤 다시 열어 주세요.')
    if(style==='mall')notes.push('상가 월급여내역은 Q열 실수령을 기준으로 합니다. U열은 별도 계산으로 나누어 확인하세요.')
    notes.push('이름은 첫 글자만 표시합니다. 성명만 같은 경우는 비교 후보로 표시하고 자동 입력하지 않습니다. 사번과 입사일이 서로 다르면 연결하지 않습니다.')
    if(tx)notes.push('입금 계좌·은행·예금주를 원본과 직접 대조하세요. 이체를 실행하거나 계좌 소유자를 확인하는 기능은 없습니다.')
    else notes.push('급여와 보험료는 파일의 명시 금액 기준입니다. 빈칸·오류는 0원으로 간주하지 않으며, 요율·세액이나 산재보험료를 추정하지 않습니다.')
    const refs=[]
    if(!mismatch(book))for(const key of Object.keys(titles)){
      const files=sources[key]||[]
      if(key==='insurance'&&tx&&files.length){
        notes.push('이체 명단에는 보험료 항목이 없습니다. 보험료 명세는 급여 검산에서 급여대장과 대조하세요.')
        continue
      }
      for(const [i,source] of files.entries()){
        const label=titles[key]+(files.length>1?' '+(i+1):'')
        const b=key==='staff'?staffBook(source,ym):parse(source,key,ym)
        if(!b||!b.rows.length){
          issues.push(label+'에서 해당 월의 직원별 자료를 찾지 못했습니다.')
          continue
        }
        if(mismatch(b)){
          issues.push(label+'의 월 표기('+ (b.ym||b.hint)+')가 달라 대조에서 제외했습니다.')
          continue
        }
        if(!b.ym&&key!=='staff')notes.push(label+'에 귀속월이 없습니다. 동일한 사업장과 월의 파일인지 원본을 확인하세요.')
        if(b.incomplete)issues.push(label+'에 일부 누락되거나 읽기 범위를 넘은 자료가 있습니다.')
        if(key==='payroll'&&b.total&&totals.some(k=>b.total[k]==null||totalOf(b.rows,k)!==b.total[k])){
          b.incomplete=true
          issues.push(label+'의 합계행을 확인할 수 없거나 직원별 합과 달라 자동 입력을 보류합니다.')
        }
        b.label=label
        refs.push(prepare(b))
      }
    }

    const problems=new Map(rows.map(p=>[p,[]])),suggestions=new Map(),accountIssues=new Map()
    const problem=(p,why)=>problems.get(p).push(why)
    const targetSuitable=!!book.ym&&!book.incomplete&&!mismatch(book)&&!stale
    for(const p of rows){
      if(!p.name)problem(p,'성명 없음')
      if(p.id&&book.ids.get(p.id)?.length>1)problem(p,'사번 중복')
      if(p.name&&book.names.get(p.name)?.length>1)problem(p,'동명이인 확인')
      if(p.join&&p.join.slice(0,7)>ym)problem(p,'입사 전')
      if(p.leave&&p.leave.slice(0,7)<ym)problem(p,'퇴사 이후')
      if(tx){
        const flags=[]
        if(!p.bank)flags.push('은행 없음')
        if(!p.accountOK)flags.push('계좌 형식 확인')
        if(book.accounts.get(p.bank+'-'+p.dest)?.length>1)flags.push('은행·계좌 중복')
        accountIssues.set(p,flags)
        for(const flag of flags)problem(p,flag)
      }else{
        if(p.gross==null||p.deduct==null)problem(p,'합계 누락·오류')
        if(totals.every(k=>p[k]!=null)&&p.gross-p.deduct!==p.net)problem(p,'지급 − 공제 불일치')
        if(p.components)for(const [k,c] of Object.entries(p.components)){
          if(c.invalid)problem(p,labels[k]+' 구성 항목 오류')
          else if(c.sum!=null&&c.sum!==p[k])problem(p,labels[k]+'와 기재 항목 합 불일치')
        }
        if(p.altNet!=null&&p.altNet!==p.net)problem(p,'Q열·U열 다름')
      }
      if(p.net==null)problem(p,'금액 누락·오류')
      else if(p.net<=0)problem(p,'0원 이하 확인')
    }
    const money=(p,k,suggest,reason)=>{
      const addr=p.addr[k]
      if(!addr)return '—'
      const c=ws[addr]
      if(c?.t==='e'||/#REF!/.test(c?.f||''))return addr+' · 수식 오류'
      if((c?.f||c?.F)&&p[k]==null)return addr+' · 재계산 필요'
      if(p[k]==null&&text(ctx.value(sheet,addr)))return addr+' · 형식 확인'
      return ctx.cell(sheet,addr,'number',suggest,reason)
    }


    const currentId=p=>p.r+'행 '+masked(p)
    const compareSections=[]
    for(const b of refs){
      const linked=new Set(), compared=[], hr=[], checks=[], premiums=[]
      let certain=0,candidates=0,conflict=0
      const payroll=b.kind==='payroll', insurance=b.kind==='insurance'
      for(const p of rows){
        const {q,strong,why}=match(book,p,b)
        if(!q){
          if(why!=='참고 명단에 없음'||b.kind!=='staff'&&!insurance)problem(p,b.label+' '+why)
          compared.push([currentId(p),'—',why,'—','—','—'])
          continue
        }
        linked.add(q)
        if(strong)certain++
        else candidates++
        const target=currentId(p), from=q.r+'행'
        if(b.kind==='attendance'){
          if(q.missing)problem(p,'출퇴근 한쪽 기록 누락')
          hr.push([target,from,why,q.punches?q.punches.size:'—',show(q.missing),show(q.late),show(q.early),show(q.annual)])
        }else if(b.kind==='staff'){
          const fact=[]
          if(q.join?.slice(0,7)===ym)fact.push('당월 입사')
          if(q.leave?.slice(0,7)===ym)fact.push('당월 퇴사')
          if(q.leave?.slice(0,7)<ym&&q.leave)fact.push('퇴사 이후')
          if(q.join?.slice(0,7)>ym)fact.push('입사 전')
          if((q.leave||p.leave)&&q.leave!==p.leave&&!tx)fact.push('퇴사일 확인')
          if(fact.length)problem(p,fact.join(' · '))
          checks.push([target,from,why,q.join?.slice(0,7)||'—',q.leave?.slice(0,7)||'—',fact.join(' · ')||'—'])
        }else if(!insurance){
          const flags=[]
          if(payroll&&!correct(q))flags.push('참고 합계 확인')
          if(b.kind==='transfer'&&(!q.accountOK||!q.bank||b.accounts.get(q.bank+'-'+q.dest)?.length>1))flags.push('참고 계좌 확인')
          if(tx&&b.kind==='transfer'&&(p.dest!==q.dest||p.bank!==q.bank))flags.push('은행·계좌 다름')
          const diff=p.net!=null&&q.net!=null?p.net-q.net:null
          if(diff===null)flags.push('금액 확인')
          else if(diff!==0)flags.push('금액 다름')
          if(payroll&&!tx){
            for(const k of ['gross','deduct','tax','local'])if(q[k]!=null&&p[k]!=null&&q[k]!==p[k])flags.push(labels[k]+' 다름')
          }
          if(flags.length){
            conflict++
            problem(p,b.label+' '+flags.join(' · '))
          }
          compared.push([target,from,why,show(q.net),show(diff),flags.join(' · ')||'금액 일치'])
          // Fill only an actual empty target. Never infer pay from attendance,
          // transfer totals, fee percentages, names alone or the wrong month.
          if(payroll&&strong&&targetSuitable&&b.ym===ym&&!b.incomplete&&correct(q)&&q.net>0&&
            sources.payroll?.length===1&&p.net==null&&!text(ctx.value(sheet,p.addr.net))&&
            p.name&&q.name&&(!q.join||q.join.slice(0,7)<=ym)&&(!q.leave||q.leave.slice(0,7)>=ym)&&
            (!p.join||p.join.slice(0,7)<=ym)&&(!p.leave||p.leave.slice(0,7)>=ym)&&
            (tx?!accountIssues.get(p).length:consistent(p)&&p.gross===q.gross&&p.deduct===q.deduct)){
            suggestions.set(p,q.net)
          }
        }
        if(!tx&&(insurance||payroll)){
          for(const k of fees){
            if(!q.addr[k]||!p.addr[k])continue
            const n=q[k],v=p[k]
            if(n==null&&v==null)continue
            const flag=n==null||v==null?'기재 여부 확인':n===v?'일치':'금액 다름'
            if(flag!=='일치')problem(p,labels[k]+' '+flag)
            premiums.push([target,from,why,labels[k],show(v),show(n),flag])
          }
        }
      }
      const extras=b.rows.filter(q=>!linked.has(q)&&(b.kind!=='staff'||[q.join,q.leave].some(d=>d?.slice(0,7)===ym)))
      const desc='대상 '+rows.length+'행 · 참고 '+b.rows.length+'행 · 사번 또는 성명·입사일 일치 '+certain+'건 · 성명 후보 '+candidates+'건'
      notes.push(b.label+' 대조 · '+desc)
      if(conflict)issues.push(b.label+' 대조에서 '+conflict+'건의 금액 또는 계좌를 확인하세요.')
      queue(compareSections,b.label+' 대조',desc+' · 차이는 대상 금액에서 참고 금액을 뺀 값입니다.',
        ['대상','참고 행','대조 기준','참고 금액','차이','검토'],compared)
      queue(compareSections,b.label+' 기록',desc+' · 출근 시각이 있는 날짜만 집계합니다. 공란은 결근으로 판정하지 않습니다.',
        ['대상','참고 행','대조 기준','출근 기록 일수','한쪽 누락','지각','조퇴','연차'],hr)
      queue(compareSections,b.label+' 현황',desc+' · 당월 입사·퇴사와 기간 차이를 확인하세요.',
        ['대상','참고 행','대조 기준','입사월','퇴사월','검토'],checks)
      queue(compareSections,b.label+' 공제 비교',desc+' · 국민연금, 건강·고용보험, 장기요양의 항목별 금액입니다.',
        ['대상','참고 행','대조 기준','항목','대상 금액','참고 금액','검토'],premiums)
      if(insurance&&!tx){
        const counts=[]
        for(const k of fees){
          if(!b.fields[k])continue
          const lhs=rows.filter(p=>p[k]!=null),rhs=b.rows.filter(p=>p[k]!=null)
          const l=totalOf(lhs,k),r=totalOf(rhs,k)
          counts.push([labels[k],lhs.length,rhs.length,show(l),show(r),l==null||r==null?'—':l-r])
          if(lhs.length!==rhs.length||l!==r)issues.push(labels[k]+'의 기재 인원 또는 금액이 보험료 명세와 다릅니다.')
        }
        queue(compareSections,b.label+' 인원·합계','중복을 포함한 직원별 기재 행 수와 기재액의 합입니다. 보험 가입 인원은 원본에서 확인하세요.',
          ['항목','급여 기재 행','명세 기재 행','급여 공제액','명세 금액','차이'],counts)
      }
      if(extras.length){
        issues.push(b.label+'에서 '+extras.length+'행이 연결되지 않았습니다. 동명이인과 누락 여부를 확인하세요.')
        queue(compareSections,b.label+' 미연결','참고 명단에서 대상 행을 찾지 못했거나 중복·불일치로 연결을 보류했습니다.',
          ['참고 행','항목'],extras.map(q=>[currentId(q),b.kind==='staff'?(q.leave?.slice(0,7)===ym?'당월 퇴사':'당월 입사'):b.label]))
      }
    }

    const flagged=rows.filter(p=>problems.get(p).length)
    const status=p=>[...new Set(problems.get(p))].join(' · ')||'—'
    if(flagged.length)issues.unshift('대상 '+rows.length+'행 중 '+flagged.length+'행을 확인하세요. 검토 목록에서 항목별 사유를 볼 수 있습니다.')
    stats.push(['대상',rows.length,'행'])
    if(!tx)stats.push(['지급 합계',show(showSum(book,'gross')),'원'],['공제 합계',show(showSum(book,'deduct')),'원'])
    stats.push([tx?'이체 합계':'실수령',show(showSum(book,'net')),'원'],['검토',flagged.length,'행'])
    const netField=p=>money(p,'net',suggestions.get(p),'동일 월 급여대장과 직원 정보 및 지급·공제 합계 확인')
    if(tx){
      queue(sections,'이체 명단','계좌는 끝 두 자리만 표시합니다. 계좌·은행 변경은 반드시 원본에서 검토하세요.',
        ['위치','은행 기재','계좌 끝자리','지급액','검토'],
        rows.map(p=>[currentId(p),p.bank?'있음':'없음',p.accountOK?'••'+p.dest.slice(-2):'확인',netField(p),status(p)]))
    }else{
      queue(sections,'급여 검산','지급 합계에서 공제 합계를 빼고 실수령액과 비교합니다. 차이는 계산값에서 기재액을 뺀 금액입니다.',
        ['위치','지급 합계','공제 합계','실수령','차이','검토'],
        rows.map(p=>[currentId(p),money(p,'gross'),money(p,'deduct'),netField(p),
          totals.every(k=>p[k]!=null)?p.gross-p.deduct-p.net:'—',status(p)]))
    }
    queue(sections,'검토 목록','직원의 원본 행 번호로 확인하세요. 성명이 같아도 자동으로 병합하지 않습니다.',
      ['위치','확인 사유'],flagged.map(p=>[currentId(p),status(p)]))
    if(!tx){
      const summary=[]
      for(const k of [...totals,...fees,'tax','local']){
        if(!rows.some(p=>p.addr[k]))continue
        const explicit=rows.filter(p=>p[k]!=null)
        const sum=totalOf(explicit,k),total=book.total?.[k],diff=sum!=null&&total!=null?sum-total:null
        if(diff!=null&&diff!==0)issues.push(labels[k]+'의 기재액 합과 원본 합계가 다릅니다. 누락·변경된 행을 확인하세요.')
        const offer=targetSuitable&&sum!=null&&rows.length===explicit.length&&rows.every(correct)&&diff!==0?sum:undefined
        summary.push([labels[k],explicit.length,rows.length-explicit.length,show(sum),
          book.total?money(book.total,k,offer,'직원별 기재액 전체 합산'):'—',show(diff)])
      }
      queue(sections,'인원·공제 집계','기재된 금액만 합산합니다. 미기재·오류 건이 있으면 전체 금액으로 사용할 수 없습니다.',
        ['항목','기재 행','미확인 행','기재액 합','원본 합계','차이'],summary)
      const cols=[...fees,'tax','local','other'].filter(k=>rows.some(p=>p.addr[k]))
      if(cols.length)queue(sections,'보험료·세금','본인부담액 등 양식에 표시된 항목을 확인하세요. 항목을 수정한 뒤 총공제액도 검토하세요.',
        ['위치',...cols.map(k=>labels[k])],rows.map(p=>[currentId(p),...cols.map(k=>money(p,k))]))
      if(style==='wage'){
        queue(sections,'지급·공제 항목 검산','각 직원의 세 줄에 적힌 지급 항목과 공제 항목을 따로 더했습니다. 기록이 비어 있거나 오류가 있으면 합계를 제안하지 않습니다.',
          ['위치','지급 항목 합','지급 합계','공제 항목 합','공제 합계'],rows.map(p=>[
            currentId(p),show(p.components.gross.sum),show(p.gross),show(p.components.deduct.sum),show(p.deduct)]))
        for(const [k,parts] of Object.entries(book.parts)){
          const extra=parts.filter(([col,offset])=>rows.some(p=>{
            const a=col+(p.r+offset)
            return ![...fees,'tax','local','other'].some(key=>p.addr[key]===a) &&
              (amount(ws[a]?.v)!=null||amount(ctx.value(sheet,a))!=null)
          }))
          if(!extra.length)continue
          const columns=extra.map(([col,offset])=>col==='C'&&!offset?'기본급':col+(6+offset)+' 항목')
          const title=k==='gross'?'기본급·수당':'기타 공제 항목'
          queue(sections,title,'원본의 항목 제목이 있는 셀 주소를 표시합니다. 수정 시 지급·공제 및 실수령 합계를 함께 확인하세요.',
            ['위치',...columns],rows.map(p=>[currentId(p),...extra.map(([col,offset])=>{
              const a=col+(p.r+offset)
              return money({addr:{item:a},item:amount(ctx.value(sheet,a))},'item')
            })]))
        }
      }
      if(style==='mall'){
        const fields=['monthly','base','leavePay','extra','otherGross','food','retirement']
        queue(sections,'상가 지급 항목','수식 칸은 원본의 계산식을 유지합니다.',
          ['위치','월 급여','기본급','휴일수당','시간수당','기타','식대','퇴직연금'],rows.map(p=>[currentId(p),...fields.map(k=>money(p,k))]))
        queue(sections,'상가 별도 산식','U열의 실수령액은 Q열과 따로 확인합니다.',
          ['위치','U열 지급','T열 공제','U열 실수령','Q열 실수령'],rows.filter(p=>p.addr.altNet).map(p=>
            [currentId(p),money(p,'altGross'),money(p,'altDeduct'),money(p,'altNet'),show(p.net)]))
      }
    }
    sections.push(...compareSections)
    return {sheet,notes,issues,stats,sections}
  }
  self.FormDrivers.payroll=ctx=>driver(ctx,'payroll')
  self.FormDrivers.transfer=ctx=>driver(ctx,'transfer')
})()
