// Fee summaries and per-store schedules have separate editable sources.
// Probe header signatures before mapping any coordinates to an input.
;(() => {
  'use strict'
  const clean=x=>String(x??'').normalize('NFKC').replace(/\s/g,'')
  const fmt=v=>v==null?'확인 필요':v.toLocaleString('ko-KR',{maximumFractionDigits:4})
  const sum=(...numbers)=>numbers.some(v=>v==null)?null:numbers.reduce((n,v)=>n+v,0)
  const gap=(a,b)=>a==null||b==null?null:Math.round((b-a)*10000)/10000
  const summary=ws=>/금월부과액/.test(clean(ws?.S4?.v))&&/장기수선/.test(clean(ws?.D7?.v))&&/합계/.test(clean(ws?.A23?.v))
  const shops=ws=>/면적/.test(clean(ws?.C5?.v))&&/장기수선/.test(clean(ws?.L6?.v))&&/부가/.test(clean(ws?.V6?.v))&&/총납부/.test(clean(ws?.AA5?.v))&&/소계/.test(clean(ws?.A12?.v))
  function structure(book,kind){
    const check=kind==='feeTotal'?summary:shops
    const matches=book?.SheetNames?.filter((n,i)=>!book.Workbook?.Sheets?.[i]?.Hidden&&check(book.Sheets[n]))
    if(matches?.length===1)return matches[0]
    // Individual print sheets repeat the headers but reference the master.
    const masters=matches?.filter(n=>!book.Sheets[n].A3?.f&&!book.Sheets[n].A3?.F)
    return masters?.length===1?masters[0]:undefined
  }

  // Restricted, read-only arithmetic for the fee templates. Never execute
  // workbook text. Unsupported formulas produce "확인 필요", never a guessed amount.
  function calculator(book,read) {
    const memo=new Map()
    let budget=120000
    const fail=()=>{throw Error('계산 불가')}
    function resolve(sheet,addr,depth=0) {
      const key=sheet+'!'+addr
      if(memo.has(key))return memo.get(key)??fail()
      const ws=book.Sheets[sheet]
      if(!ws||depth>42||--budget<0)fail()
      memo.set(key,null)
      const c=ws[addr]
      if(c?.t==='e')fail()
      const raw=read(sheet,addr)
      const answer=c?.f ? calculate(c.f,sheet,depth) :
        raw===''||raw==null||c?.t==='z'&&raw===undefined ? 0 :
        typeof raw==='number'?raw:fail()
      if(!Number.isFinite(answer))fail()
      memo.set(key,answer)
      return answer
    }
    function calculate(expr,sheet,depth) {
      if(expr.length>1024)fail()
      const input=expr.trim().replace(/^=/,'')
      const rx=/(?:'(?:[^']|'')+'|[\w가-힣]+)!|\$?[a-z]{1,3}\$?\d{1,6}|(?:\d+\.?\d*|\.\d+)|[a-z]+|[-+*/%(),:]|\s+/iy
      const tokens=[]
      for(let i=0;i<input.length;){
        rx.lastIndex=i
        const m=rx.exec(input)
        if(!m)fail()
        if(m[0].trim())tokens.push(m[0])
        i=rx.lastIndex
      }
      let i=0
      const peek=()=>tokens[i]
      const take=t=>peek()===t&&(i++,true)
      const want=t=>take(t)||fail()
      const ref=()=>{
        const addr=tokens[i++]?.replaceAll('$','').toUpperCase()
        if(!/^[A-Z]{1,3}[1-9]\d{0,5}$/.test(addr))fail()
        return addr
      }
      // SUM ignores text and booleans in referenced cells, including
      // annotated rows. A text operand in arithmetic is still unsupported.
      const summand=(s,a)=>{
        const c=book.Sheets[s]?.[a],v=read(s,a)
        if(!c?.f&&c?.t!=='e'&&(typeof v==='string'||typeof v==='boolean'))return 0
        return resolve(s,a,depth+1)
      }
      function atom(){
        if(take('-'))return -atom()
        if(take('+'))return atom()
        if(take('(')){const n=sum();want(')');return n}
        if(/^[.0-9]/.test(peek()))return Number(tokens[i++])
        if(/^(SUM|ROUND|ROUNDUP|ROUNDDOWN)$/i.test(peek())){
          const f=tokens[i++].toUpperCase()
          want('(')
          if(f==='SUM'){
            function argument(){
              const saved=i
              let s=sheet
              if(peek()?.endsWith('!'))s=tokens[i++].slice(0,-1).replace(/^'|'$/g,'').replaceAll("''","'")
              if(/^\$?[A-Z]{1,3}\$?\d+$/i.test(peek())&&[',',')'].includes(tokens[i+1]))return summand(s,ref())
              i=saved
              return sum()
            }
            let n=argument()
            while(take(','))n+=argument()
            want(')')
            return n
          }
          const val=sum()
          want(',')
          const digits=sum()
          want(')')
          if(!Number.isInteger(digits)||Math.abs(digits)>12)fail()
          const scale=10**digits, positive=+Math.abs(val*scale).toPrecision(15)
          const round=f==='ROUND'?Math.round:f==='ROUNDUP'?Math.ceil:Math.floor
          return Math.sign(val)*round(positive)/scale
        }
        let target=sheet
        if(peek()?.endsWith('!'))target=tokens[i++].slice(0,-1).replace(/^'|'$/g,'').replaceAll("''","'")
        const start=ref()
        if(!take(':'))return resolve(target,start,depth+1)
        const end=ref()
        const a=XLSX.utils.decode_cell(start), b=XLSX.utils.decode_cell(end)
        if(a.r>b.r||a.c>b.c||(b.r-a.r+1)*(b.c-a.c+1)>1000)fail()
        let n=0
        for(let r=a.r;r<=b.r;r++)for(let c=a.c;c<=b.c;c++)
          n+=summand(target,XLSX.utils.encode_cell({r,c}))
        return n
      }
      function factor(){const n=atom();return take('%')?n/100:n}
      function mul(){
        let n=factor()
        while(peek()==='*'||peek()==='/')n=take('*')?n*factor():(i++,n/factor())
        return n
      }
      function sum(){
        let n=mul()
        while(peek()==='+'||peek()==='-')n=take('+')?n+mul():(i++,n-mul())
        return n
      }
      const n=sum()
      if(i!==tokens.length||!Number.isFinite(n))fail()
      return n
    }
    return (sheet,addr)=>{try{return resolve(sheet,addr)}catch{return null}}
  }

  function periodCheck(value,label,ym,kind,issues) {
    const text=String(value??'')
    const [year,month]=ym.split('-')
    const last=new Date(Date.UTC(+year,+month,0)).getUTCDate()
    const dates=[...text.matchAll(/(?<!\d)(\d{4})([년./-]\s*)(\d\d?)([월./-]\s*)(\d\d?)(?!\d)/g)]
    if(dates.length!==2){
      issues.push(label+'의 시작일과 종료일을 읽을 수 없습니다.')
      return {}
    }
    const [a,b]=dates
    const key=t=>t[1]+'-'+t[3].padStart(2,'0')
    const stamp=t=>Date.UTC(+t[1],+t[3]-1,+t[5])
    const valid=t=>new Date(stamp(t)).getUTCMonth()===+t[3]-1&&new Date(stamp(t)).getUTCDate()===+t[5]
    const duration=(stamp(b)-stamp(a))/86400000+1
    const normal=valid(a)&&valid(b)
    if(!normal)issues.push(label+'에 달력에 없는 날짜가 있습니다. '+(!valid(a)?a[0]:b[0]))
    if(duration<1||duration>40)issues.push(label+'의 사용 기간이 한 달 범위를 벗어납니다.')
    if(key(a)!==ym)issues.push(label+' 시작월과 귀속월이 다릅니다.')
    const info={valid:normal&&key(a)===ym&&duration>=1&&duration<=40,range:[key(a),+a[5],key(b),+b[5]].join('/')}
    if(kind!=='billing')return info
    const partial=+a[5]!==1||key(a)!==ym||key(b)!==ym||+b[5]<last||+b[5]>31
    if(partial){
      issues.push(label+'에 일할 또는 별도 기간이 있습니다. 시작일·종료일과 점포별 배분을 확인하세요.')
      return {...info,partial:true}
    }
    const end=b.index+b[0].length
    const next=text.slice(0,end-b[5].length)+last+text.slice(end)
    return {...info,suggestion:+b[5]>last?next:undefined}
  }
  const chargeRows=[
    ['일반관리비','F12'],['화재보험료','O12'],['장기수선충당금','L12'],['전용 전기','U12'],['공용 전기','U13'],
    ['부가세','V12'],['전력기금','W12'],['TV 수신료','X12'],['전용 수도','S12'],['공용 수도','S13'],
    ['방화·전기관리','H12','I12'],['청소비','J12'],['관리직 등','G12'],['전화비','K12'],['정화조','N12'],
    ['소방·전기 점검','P12'],['기타 수리','Q12'],['공용부 관리비','M12'],['합계','Z12']
  ]
  // Reconcile the actual path S23 → charge rows → store subtotals → Z12.
  // V12 is a display subtotal. The two invoices use V8 and V10 directly.
  function reconcileFees(t,d,total,detail,delta,section){
    const report=[],rows=[],items=[]
    const formula=(ws,a)=>clean(ws[a]?.f).toUpperCase().replaceAll('$','').replace(/^=/,'')
    const signed=n=>(n>0?'+':'')+fmt(n)+'원'
    const add=(label,where,n,why)=>{
      if(n)rows.push([label,where,n,why])
    }
    const charges=chargeRows.slice(0,-1).map(([name,...cols],i)=>({
      name,cols,addr:'S'+(i+5),a:t('S'+(i+5)),b:sum(...cols.map(d))
    }))
    if(delta==null||!total.S23||!detail.Z12||!detail.Z8||!detail.Z10||
       charges.some(x=>!Number.isFinite(x.a)||!Number.isFinite(x.b)))
      return ['항목별 차이 미확인 · 총괄표 S5~S23과 명세서 항목별 소계, Z8·Z10·Z12를 확인하세요.']
    const before=gap(t('S23'),sum(...charges.map(x=>x.a)))
    const omit=/-S21$/.test(formula(total,'S23'))&&before===t('S21')
    add('총괄표 합계 기준','S23 → S5~S22',before,omit?'합계에서 제외한 기타 수리비 S21을 항목 대조에만 복원':'전체 항목 합과 S23의 차이 · 합계 범위 확인 필요')
    for(const {name,cols,addr,a,b} of charges){
      const n=gap(a,b)
      if(!n)continue
      let why='명세서 '+fmt(b)+'원 − 총괄표 '+fmt(a)+'원'
      const extra=formula(detail,'F8').match(/^ROUNDUP\(C8\*D17,-1\)\+(\d+)$/)
      if(addr==='S5'&&extra&&formula(detail,'F12')==='SUM(F8:F11)')
        why+=' · F8에 가산된 '+fmt(+extra[1])+'원 포함'
      if(addr==='S12'&&formula(detail,'X12')==='X10')why+=' · 두 번째 점포 X10만 반영'
      add(name,addr+' / '+cols.join('+'),n,why)
      items.push(name+' '+signed(n))
    }
    const adjustments=rows.length
    const amount=(...addresses)=>sum(...addresses.map(d))
    const r=amount('R8','R10'),w=amount('T8','T10'),y=amount('Y8','Y10'),z=amount('Z8','Z10')
    const display=letters=>sum(...charges.filter(x=>letters.includes(x.cols[0][0])).map(x=>x.b))
    const electric=display('UVWX')
    if([r,w,y,z].every(Number.isFinite)){
      add('관리비 소계','R8 + R10 / F12~Q12',gap(display('FGHIJKLMNOPQ'),r),'점포별 관리비와 항목 합의 차이')
      add('수도 소계','T8 + T10 / S12 + S13',gap(display('S'),w),'점포별 수도료와 항목 합의 차이')
      const f=a=>formula(detail,a)
      const bases=[amount('V9','W8','W9','X8','X9'),amount('V11','W10','X10')]
      const rounded='ROUNDDOWN((V11+W10+X10),-1)'
      const known=f('V9')==='SUM(U8:U9,V8)'&&f('V11')==='U10+U11+V10'&&
        f('Y8')==='ROUND(SUM(V9,W8:X9),0)'&&[rounded,'('+rounded+')'].includes(f('Y10'))
      if(known&&bases.every(Number.isFinite)&&Number.isFinite(amount('V8','V10'))){
        const vat=gap(d('V12'),amount('V8','V10'))
        add('부가세 반영 기준','V8 + V10 − V12',vat,'점포별 전기료는 V12 대신 V8·V10을 사용')
        add('전기료 구성액','V9·V11, W·X열',gap(electric+vat,sum(...bases)),'부가세 외 전기료 구성액과 표시 소계 차이')
        add('첫 점포 전기료 반올림','Y8',gap(bases[0],d('Y8')),'원 단위 반올림')
        add('두 번째 점포 전기료 절사','Y10',gap(bases[1],d('Y10')),'십 원 미만 절사')
      }else add('전기료 소계','Y8 + Y10 / U12~X13',gap(electric,y),'점포별 전기료와 항목 합의 차이 · 수식 확인 필요')
      add('점포별 합계','Z8 + Z10',gap(sum(r,w,y),z),'관리비·수도·전기 합산과 점포별 청구액의 차이')
      add('최종 합계','Z12',gap(z,d('Z12')),'두 점포 합산과 명세서 합계의 차이')
    }
    const rest=gap(sum(...rows.map(x=>x[2])),delta)
    add('추가 확인 필요','S23 / Z12',rest,'항목별 비교만으로 설명되지 않는 차이')
    if(!rows.length)return report
    if(before)report.push('총괄표 합계 기준 '+signed(before)+' · '+rows[0][3])
    if(items.length)report.push('항목별 차이 · '+items.join(', '))
    for(const [label,where,n,why] of rows.slice(adjustments))report.push(label+' '+signed(n)+' ('+where+') · '+why)
    rows.push(['최종 차이','Z12 − S23',delta,'명세서 합계에서 총괄표 부과액을 뺀 값'])
    section('부과액 차이의 원인',['항목','위치','차이','계산 근거'],rows.map(([k,a,n,why])=>[k,a,signed(n),why]),
      '위에서부터 차이를 한 번씩 더하면 최종 차이가 됩니다. 표시 소계와 실제 점포별 청구액의 계산 경로를 구분했습니다.')
    return report
  }
  self.FormDrivers.fees=ctx=>{
    const {wb,kind,ym,sources={}}=ctx
    const isSum=kind==='feeTotal'
    const home=structure(wb,kind)
    const sheet=ctx.sheet||home||wb.SheetNames[0]
    const ws=wb.Sheets[sheet]
    const stats=[],issues=[],notes=[],sections=[]
    const output={sheet,stats,issues,notes,sections}
    const section=(title,columns,rows,description='')=>sections.push({title,columns,rows,description})
    if(!home || !ws){
      issues.push('지원하는 관리비 양식을 찾지 못했습니다. 금월 부과액과 합계가 있는 총괄표 또는 점포별 소계가 있는 명세서를 선택하세요.')
      return output
    }
    const other=isSum?'feeDetail':'feeTotal'
    const others=sources[other]||[]
    const peer=others.length===1?others[0]:null
    const ref=structure(peer,other)
    const ts=isSum?home:ref, ds=isSum?ref:home
    const tb=isSum?wb:peer, db=isSum?peer:wb
    const read=(b,s,a)=>b===wb?ctx.value(s,a):b?.Sheets[s]?.[a]?.v
    const calc=book=>calculator(book,(s,a)=>read(book,s,a))
    const tCalc=ts&&calc(tb), dCalc=ds&&calc(db)
    const t=addr=>ts?tCalc(ts,addr):null
    const d=addr=>ds?dCalc(ds,addr):null
    const totalValue=a=>read(tb,ts,a),detailValue=a=>read(db,ds,a)
    const change=(addr,type,suggest,why)=>ctx.cell(sheet,addr,type,suggest,why)
    const localCalc=isSum?tCalc:dCalc
    const field=(addr,suggest,why)=>{
      const cell=ws[addr]
      if(cell?.f||cell?.F)return fmt(localCalc(sheet,addr))+' · 수식'
      if(cell?.t==='s'&&cell.v)return '문자 확인'
      if(suggest==null||suggest===ctx.value(sheet,addr))return change(addr,'number')
      return change(addr,'number',suggest,why)
    }
    if(!ref)issues.push(others.length>1?'비교할 상대 양식 한 개를 선택하세요. 월 전체 자료와 일할 자료를 구분해 주세요.':
      (isSum?'점포별 명세서':'관리비 총괄표')+'를 함께 선택하면 항목별로 맞춰 볼 수 있습니다.')
    const hints=output.auditNotes=[]
    let tp,dp,headOK=false,titleOK=false
    if(ts){
      const heading=clean(totalValue('A3'))
      const hit=/(\d{4})년(\d\d?)월/.exec(heading)
      headOK=!!hit&&hit[1]+'-'+hit[2].padStart(2,'0')===ym
      if(!headOK)issues.push('총괄표 A3의 부과월과 귀속월을 확인하세요.')
      tp=periodCheck(totalValue('A52'),'총괄표 전기 A52',ym,'billing',issues)
      periodCheck(totalValue('A66'),'총괄표 수도 A66',ym,'water',issues)
      const unused=t('S18')===0&&t('A107')===0&&(!ds||d('K12')===0&&d('E43')===0)
      const phone=periodCheck(totalValue('B105'),'총괄표 전화 B105',ym,'phone',unused?[]:issues)
      if(unused&&!phone.valid)hints.push('전화비 B105는 이전 기간 표시입니다. 이번 달 발생액과 부과액이 모두 0원이어서 날짜를 유지합니다.')
    }
    if(ds){
      dp=periodCheck(detailValue('A3'),'점포별 산출 기간 A3',ym,'billing',issues)
      const title=clean(detailValue('A1')).match(/(?:(\d{4})년)?(\d\d?)월/)
      titleOK=!!title&&+title[2]===+ym.slice(5)&&(!title[1]||title[1]===ym.slice(0,4))
      if(!titleOK)issues.push('점포별 제목의 월과 귀속월이 다릅니다. A1을 확인하세요.')
    }
    if(ts&&ds&&tp.range!==dp.range)issues.push('총괄표 전기와 점포별 명세서의 기간이 다릅니다. 동일 기간 자료인지 확인하세요.')
    const coordinated=ts&&ds&&tp.valid&&dp.valid&&!tp.partial&&!dp.partial&&tp.range===dp.range&&headOK&&titleOK
    if(coordinated===false&&ts&&ds)notes.push('기간이 일치하는 정상 월 자료에서만 상대 파일의 숫자를 제안합니다.')
    for(const [book,role] of [[tb,'총괄표'],[db,'명세서']])for(const n of book?.SheetNames||[]){
      const sh=book.Sheets[n]
      const errors=Object.keys(sh||{}).filter(a=>sh[a]?.t==='e'||sh[a]?.f?.includes('#REF!'))
      if(errors.length)issues.push(role+' 원본의 수식·참조 오류 '+errors.length+'개 · '+n+' · '+errors.join(', '))
    }
    // An empty line item contributes zero, but an absent grand total
    // cannot be used as evidence that the two forms agree.
    const total=(book,s,addr,calc)=>s&&(book.Sheets[s]?.[addr]?.f||clean(read(book,s,addr)))?calc(addr):null
    const feeTotal=total(tb,ts,'S23',t),feeDetail=total(db,ds,'Z12',d),delta=gap(feeTotal,feeDetail)
    if(ts&&ds&&feeTotal!=null&&feeDetail!=null){
      const matches=feeTotal===tb.Sheets[ts].S23?.v&&feeDetail===db.Sheets[ds].Z12?.v
      hints.push(matches?'두 원본에 저장된 합계와 앱에서 다시 계산한 합계가 각각 일치합니다.':
        '원본에 저장된 합계와 현재 검산 결과가 다르거나 저장된 값이 없습니다. 입력값과 Excel 재계산 결과를 확인하세요.')
    }
    if(ts)stats.push(['총괄 부과액',fmt(feeTotal),'원'])
    if(ds)stats.push(['점포별 합계',fmt(feeDetail),'원'])
    if(ts&&ds)stats.push(['명세서 − 총괄표',fmt(delta),'원'])
    if(ds)stats.push(['납부액 합산',fmt(d('AA12')),'원'])
    if((ts&&feeTotal==null)||(ds&&feeDetail==null))issues.push('합계 수식 일부를 웹에서 해석할 수 없습니다. 원본 수식과 Excel 계산 결과를 확인하세요.')
    output.reconciliation=ts&&ds?reconcileFees(t,d,tb.Sheets[ts],db.Sheets[ds],delta,section):[]
    if(delta)issues.push('부과액 차이 · 점포별 합계가 총괄표보다 '+fmt(Math.abs(delta))+'원 '+(delta>0?'많습니다.':'적습니다.')+' '+(output.reconciliation[0]?.includes('미확인')?output.reconciliation[0]:'부과액 차이의 원인을 확인하세요.'))
    if(sheet===home){
      const rows=[]
      const dateRow=(title,addr,v)=>{
        const next=v===ctx.value(sheet,addr)?undefined:v
        rows.push([title,change(addr,'text',next,next?'선택한 귀속월 기준':'')])
      }
      if(isSum){
        dateRow('부과월','A3',tp.partial?undefined:ym.slice(0,4)+'년 '+ym.slice(-2)+'월')
        dateRow('전기 기간','A52',headOK&&!ws.A52?.f?tp.suggestion:undefined)
        dateRow('수도 기간','A66')
        dateRow('전화 기간','B105')
      }else{
        const orig=String(ctx.value(sheet,'A1')??'')
        dateRow('제목','A1',dp.partial?undefined:orig.replace(/\d\d?월/,Number(ym.slice(5))+'월'))
        dateRow('산출 기간','A3',titleOK&&!ws.A3?.f?dp.suggestion:undefined)
      }
      section('부과 기간',['항목','표시 문구'],rows,'기간 문구를 바꾸어도 실제 사용량과 일할 금액은 자동으로 바뀌지 않습니다.')
    }else{
      notes.push('선택한 시트는 원장에서 가져오는 출력용 시트입니다. 금액 입력과 기간 수정은 '+home+' 시트에서 하세요.')
      if(ws.A1?.t==='s'&&!ws.A1.f)section('출력용 시트 제목',['구분','입력'],[['제목',change('A1','text')]])
    }
    if(ts&&ds){
      const values=chargeRows.map(([name,...cols],i)=>{
        const addr='S'+(i+5),a=t(addr),b=sum(...cols.map(d))
        return [name,addr+' / '+cols.join('+'),fmt(a),fmt(b),fmt(gap(a,b))]
      })
      section('총괄표와 점포별 명세서 대조',['항목','총괄 / 점포별','총괄표','점포별','차이'],values,
        '점포별 금액에서 총괄표 금액을 뺀 값입니다. 원 단위이며 빈 금액 칸은 합산 시 0으로 봅니다. 실제 청구 범위와 수동 보정에 따라 차이가 있을 수 있습니다.')
    }

    if(ds){
      const dw=db.Sheets[ds]
      const vatRows=[],rows=[]
      for(const n of [8,10]){
        const store=String(detailValue('B'+n)||'점포 '+n+'행')
        const amt=c=>d(c+n)
        const sub=sum(amt('R'),amt('T'),amt('Y')),invoice=amt('Z')
        const taxBasis=sum(amt('U'),d('U'+(n+1)))
        const recorded=amt('V')
        // Follow the rounding function found in this row (only these two schemas).
        const f=String(dw['V'+n]?.f||'').replace(/\s/g,'')
        const rounding=/^ROUNDDOWN\(/i.test(f)?Math.trunc:/^ROUND\(/i.test(f)?Math.round:null
        const vat=rounding&&taxBasis!=null&&/\*10%,-1\)/.test(f)?
          Math.sign(taxBasis)*rounding(Math.abs(taxBasis)/100)*10:null
        const adjustment=gap(vat,recorded)
        if(adjustment)issues.push('점포별 V'+n+'의 부가세에 기준 계산과 '+fmt(Math.abs(adjustment))+'원의 차이가 있습니다. 수식 보정을 확인하세요.')
        if(gap(sub,invoice))issues.push('점포별 Z'+n+'의 합계와 관리비·수도·전기 소계의 합이 다릅니다.')
        rows.push([store,fmt(amt('R')),fmt(amt('T')),fmt(amt('Y')),fmt(invoice),fmt(amt('AA')),fmt(gap(invoice,amt('AA')))])
        vatRows.push([store,'V'+n,fmt(taxBasis),fmt(vat),fmt(recorded),fmt(adjustment)])
      }
      const vatGap=gap(sum(d('V8'),d('V10')),d('V12'))
      if(vatGap)issues.push('부가세 V12와 두 점포 합산의 차이는 '+fmt(vatGap)+'원입니다. 원본의 조정 수식을 확인하세요.')
      if(gap(sum(d('AA8'),d('AA10')),d('AA12')))issues.push('AA12의 총납부액이 점포별 납부액 합산과 다릅니다.')
      section('점포별 부과·납부 검산',['점포','관리비','수도','전기','합계','납부액','납부액 − 합계'],rows,'전용·공용 배분 후 원본의 보정과 절사 방식을 유지합니다.')
      section('전기 부가세 검산',['점포','위치','전기 공급액','식 기준액','부가세','차이'],vatRows,
        '원본 수식에서 10%와 십 원 단위의 반올림·절사가 확인되는 행만 기준액을 계산합니다.')
    }
    // Only a real source value can be copied. A missing cell is zero in SUM,
    // but is not an instruction to replace an existing amount with zero.
    function offerFrom(ref){
      if(!coordinated||!ref)return
      const c=tb.Sheets[ts][ref]
      if(!c?.f&&!Number.isFinite(totalValue(ref)))return
      return t(ref)
    }
    function inputs(title,fields){
      const rows=[]
      for(const [a,name,refAddr,precision] of fields){
        const v=offerFrom(refAddr)
        const proposal=v==null?undefined:precision==null?v:Number(v.toFixed(precision))
        const why=proposal==null?'':'총괄표 '+refAddr+(precision==null?'':' · '+(precision?'소수 '+precision+'자리':'정수')+' 반올림')
        rows.push([name,a,field(a,proposal,why)])
      }
      section(title,['항목','위치','입력·계산값'],rows,'수식이 있는 칸은 원래 식으로 계산합니다.')
    }
    if(sheet===home&&isSum){
      inputs('전기·수도 사용량과 금액',[
        ['G55','전용 전기 사용량 (kWh)'],['L55','전용 전기료'],['G56','공용 전기 사용량 (kWh)'],['L56','공용 전기료'],
        ['U57','부가세 첫 항목'],['Y57','부가세 두 번째 항목'],['L58','전력기금'],['L59','TV 수신료'],
        ['G68','수도 고지 사용량 (㎥)'],['L68','수도 고지 금액'],['A107','전화비 발생액']
      ])
      inputs('항목별 부과 기준',[
        ['I35','일반관리비 부과면적 (㎡)'],['J39','첫 점포 당월 보험료'],['J41','병원 당월 보험료'],
        ['M46','장기수선 첫 점포 면적 (㎡)'],['S46','첫 점포 ㎡당 단가'],['S48','병원 ㎡당 단가'],
        ['M81','방화관리자 선임료 합계'],['S81','전기안전관리자 선임료 합계'],['G113','정화조 청소비 합계'],['G125','기타 수리비 합계']
      ])
      section('금월 부과액과 전월 비교',['항목','전월','금월','증감'],chargeRows.map(([name],j)=>{
        const n=j+5
        return [name,field('M'+n),field('S'+n),fmt(gap(t('M'+n),t('S'+n)))]
      }),'수식으로 정해진 금월 금액은 위의 근거 단가·사용량을 바꾸면 다시 계산됩니다. 전월 칸은 해당 월의 원장을 확인하고 입력하세요.')
      for(const addr of ['G55','G56','G68','I35'])if(!(t(addr)>0))issues.push(addr+'의 사용량·면적이 0 이하이거나 비어 있습니다. 단가 계산을 확인하세요.')
      if(/-S21\b/i.test(ws.S23?.f||''))notes.push('이 총괄표는 금월 합계 S23 산출 시 기타 수리비 S21을 뺍니다.')
    }
    if(sheet===home&&!isSum){
      inputs('전기·수도 검침과 단가',[
        ['D17','일반관리비 단가'],['I17','전체 면적 (㎡)','I35'],
        ['G25','전용 전기 사용량 (kWh)','G55'],['G26','공용 전기 사용량 (kWh)','G56'],
        ['K25','첫 점포 전기 사용량 (kWh)'],['K26','두 번째 점포 전기 사용량 (kWh)'],
        ['M28','공용 전기 사용량 합계'],['Q28','정화조 사용량 합계'],
        ['F29','전용 전기 단가','M62',2],['F31','공용 전기 단가','S64',2],['F33','전력기금 단가','AB58',2],
        ['Q37','전용 수도 단가'],['F38','전용 수도 사용량 (㎥)','G69',0],['G38','전용 수도료','L69'],
        ['F39','공용 수도 사용량 (㎥)','G70',0],['G39','공용 수도료','L70'],
        ['T38','첫 점포 공용 수도 단가'],['T39','두 번째 점포 공용 수도 단가'],['E43','전화비 단가','AB107',2]
      ])
      const pairs=[['면적 (㎡)','C','M46'],['수도 사용량 (㎥)','E'],['일반관리','F'],['관리직 등','G',null,'K101'],
        ['방화관리','H','M79','M80'],['전기안전','I','S79','S80'],['청소용역','J',null,'K94'],['전화','K'],['장기수선','L','G46'],
        ['공용부 관리','M',null,'S22'],['정화조','N'],['화재보험','O'],['점검','P'],['기타 수리','Q'],['TV 수신료','X',null,'L59']]
      const store=n=>String(detailValue('B'+n)||'점포 '+n+'행')
      const charge=(c,n,src)=>{
        const addr=c+n
        if(!ws[addr]&&['G8','J8','M8'].includes(addr))return '—'
        // These are per-tenant allocations. Keep explicit amounts, including
        // a deliberately entered zero, even when the building total differs.
        const offer=clean(ctx.value(sheet,addr))?undefined:offerFrom(src)
        return field(addr,offer,'총괄표 '+src)
      }
      section('점포별 부과 항목',['항목',store(8),store(10)],pairs.map(([name,c,a,b])=>[name,charge(c,8,a),charge(c,10,b)]),
        '자동으로 연결된 칸은 계산값만 보여 줍니다. 입력할 때 원본의 일할·공용 배분 기준을 확인하세요.')
      if(gap(d('I17'),d('C12')))issues.push('전체 면적 I17과 점포 면적 합계 C12가 다릅니다.')
      if(d('E10')<0)issues.push('첫 점포 수도 사용량이 전체 전용 사용량보다 큽니다.')
    }
    if(self.FeeAudit&&ts&&ds)self.FeeAudit.inspect({tb,db,ts,ds,t,d,ym,tp,dp,headOK,titleOK,feeTotal,feeDetail,output})
    notes.push(...hints,'검산은 지원하는 수식에 한정됩니다. 원본의 월별 가감액과 단가 설명 문구는 새 기간에도 남으므로 최종 청구 전 확인하세요.')
    return output
  }
})()
