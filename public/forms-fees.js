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
    return book?.SheetNames?.find(n=>check(book.Sheets[n]))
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
      function atom(){
        if(take('-'))return -atom()
        if(take('+'))return atom()
        if(take('(')){const n=sum();want(')');return n}
        if(/^[.0-9]/.test(peek()))return Number(tokens[i++])
        if(/^(SUM|ROUND|ROUNDUP|ROUNDDOWN)$/i.test(peek())){
          const f=tokens[i++].toUpperCase()
          want('(')
          if(f==='SUM'){
            let n=sum()
            while(take(','))n+=sum()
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
          n+=resolve(target,XLSX.utils.encode_cell({r,c}),depth+1)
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
    const dates=[...text.matchAll(/(\d{4})([년./-]\s*)(\d\d?)([월./-]\s*)(\d\d?)/g)]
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
    if(!normal)issues.push(label+'에 달력에 없는 날짜가 있습니다.')
    if(duration<1||duration>40)issues.push(label+'의 사용 기간이 한 달 범위를 벗어납니다.')
    if(key(a)!==ym)issues.push(label+' 시작월과 귀속월이 다릅니다.')
    const info={valid:normal&&key(a)===ym,range:stamp(a)+'/'+stamp(b)}
    if(kind!=='billing')return info
    const partial=+a[5]!==1||key(a)!==key(b)||(+b[5]<new Date(Date.UTC(+b[1],+b[3],0)).getUTCDate())
    if(partial){
      issues.push(label+'에 일할 또는 별도 기간이 있습니다. 시작일·종료일과 점포별 배분을 확인하세요.')
      return {...info,partial:true}
    }
    const next=text.replace(a[0],year+a[2]+month+a[4]+'01').replace(b[0],year+b[2]+month+b[4]+last)
    return {...info,suggestion:next!==text?next:undefined}
  }
  const chargeRows=[
    ['일반관리비','F12'],['화재보험료','O12'],['장기수선충당금','L12'],['전용 전기','U12'],['공용 전기','U13'],
    ['부가세','V12'],['전력기금','W12'],['TV 수신료','X12'],['전용 수도','S12'],['공용 수도','S13'],
    ['방화·전기관리','H12','I12'],['청소비','J12'],['관리직 등','G12'],['전화비','K12'],['정화조','N12'],
    ['소방·전기 점검','P12'],['기타 수리','Q12'],['공용부 관리비','M12'],['합계','Z12']
  ]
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
    const source=(s,a)=>read(s===ts?tb:db,s,a)
    const change=(addr,type,suggest,why)=>ctx.cell(sheet,addr,type,suggest,why)
    const localCalc=isSum?tCalc:dCalc
    const label=(s,addr)=>s+'!'+addr
    const field=(addr,suggest,why)=>{
      const cell=ws[addr]
      if(cell?.f||cell?.F)return fmt(localCalc(sheet,addr))+' · 수식'
      if(cell?.t==='s'&&cell.v)return '문자 확인'
      if(suggest==null||suggest===ctx.value(sheet,addr))return change(addr,'number')
      return change(addr,'number',suggest,why)
    }
    if(!ref)issues.push(others.length>1?'비교할 상대 양식 한 개를 선택하세요. 월 전체 자료와 일할 자료를 구분해 주세요.':
      (isSum?'점포별 명세서':'관리비 총괄표')+'를 함께 선택하면 항목별로 맞춰 볼 수 있습니다.')
    let tp,dp,headOK=false
    if(ts){
      const heading=clean(source(ts,'A3'))
      const hit=/(\d{4})년(\d\d?)월/.exec(heading)
      headOK=!!hit&&hit[1]+'-'+hit[2].padStart(2,'0')===ym
      if(!headOK)issues.push('총괄표 A3의 부과월과 귀속월을 확인하세요.')
      tp=periodCheck(source(ts,'A52'),'총괄표 전기 A52',ym,'billing',issues)
      periodCheck(source(ts,'A66'),'총괄표 수도 A66',ym,'water',issues)
      periodCheck(source(ts,'B105'),'총괄표 전화 B105',ym,'phone',issues)
    }
    if(ds){
      dp=periodCheck(source(ds,'A3'),'점포별 산출 기간 A3',ym,'billing',issues)
      const title=clean(source(ds,'A1')).match(/(\d\d?)월/)
      if(title&&+title[1]!==+ym.slice(5))issues.push('점포별 제목의 월과 귀속월이 다릅니다.')
    }
    if(ts&&ds&&tp.range!==dp.range)issues.push('총괄표 전기와 점포별 명세서의 기간이 다릅니다. 동일 기간 자료인지 확인하세요.')
    const coordinated=ts&&ds&&tp.valid&&dp.valid&&!tp.partial&&!dp.partial&&tp.range===dp.range&&headOK
    if(coordinated===false&&ts&&ds)notes.push('기간이 일치하는 정상 월 자료에서만 상대 파일의 숫자를 제안합니다.')
    const errors=[]
    for(const n of wb.SheetNames){
      const sh=wb.Sheets[n]
      if(!sh)continue
      for(const a in sh)if(sh[a]?.t==='e'||sh[a]?.f?.includes('#REF!'))errors.push(label(n,a))
    }
    if(errors.length)issues.push('원본의 수식·참조 오류 '+errors.length+'개를 확인하세요. '+errors.slice(0,3).join(', '))
    const feeTotal=t('S23'), feeDetail=d('Z12'),delta=gap(feeTotal,feeDetail)
    if(ts)stats.push(['총괄 부과액',fmt(feeTotal),'원'])
    if(ds)stats.push(['점포별 합계',fmt(feeDetail),'원'])
    if(ts&&ds)stats.push(['명세서 − 총괄표',fmt(delta),'원'])
    if(ds)stats.push(['납부액 합산',fmt(d('AA12')),'원'])
    if((ts&&feeTotal==null)||(ds&&feeDetail==null))issues.push('합계 수식 일부를 웹에서 해석할 수 없습니다. 원본 수식과 Excel 계산 결과를 확인하세요.')
    if(delta)issues.push('점포별 합계가 총괄표와 '+fmt(Math.abs(delta))+'원 차이 납니다. 수리비 제외·전용 요금·절사·수식 보정 내역을 확인하세요.')
    if(sheet===home){
      const rows=[]
      const dateRow=(title,addr,v)=>{
        const next=v===ctx.value(sheet,addr)?undefined:v
        rows.push([title,change(addr,'text',next,next?'선택한 귀속월 기준':'')])
      }
      if(isSum){
        dateRow('부과월','A3',tp.partial?undefined:ym.slice(0,4)+'년 '+ym.slice(-2)+'월')
        dateRow('전기 기간','A52',tp.suggestion)
        dateRow('수도 기간','A66')
        dateRow('전화 기간','B105')
      }else{
        const orig=String(ctx.value(sheet,'A1')??'')
        dateRow('제목','A1',dp.partial?undefined:orig.replace(/\d\d?월/,Number(ym.slice(5))+'월'))
        dateRow('산출 기간','A3',dp.suggestion)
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
        const store=String(source(ds,'B'+n)||'점포 '+n+'행')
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
    function inputs(title,fields){
      const rows=[]
      for(const [a,name,refAddr,precision] of fields){
        const v=refAddr&&coordinated?t(refAddr):null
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
      const store=n=>String(source(ds,'B'+n)||'점포 '+n+'행')
      const charge=(c,n,src)=>{
        const addr=c+n
        if(!ws[addr]&&['G8','J8','M8'].includes(addr))return '—'
        const offer=coordinated&&src?t(src):null
        return field(addr,offer,'총괄표 '+src)
      }
      section('점포별 부과 항목',['항목',store(8),store(10)],pairs.map(([name,c,a,b])=>[name,charge(c,8,a),charge(c,10,b)]),
        '자동으로 연결된 칸은 계산값만 보여 줍니다. 입력할 때 원본의 일할·공용 배분 기준을 확인하세요.')
      if(gap(d('I17'),d('C12')))issues.push('전체 면적 I17과 점포 면적 합계 C12가 다릅니다.')
      if(d('E10')<0)issues.push('첫 점포 수도 사용량이 전체 전용 사용량보다 큽니다.')
    }
    notes.push('검산은 지원하는 수식에 한정됩니다. 원본의 월별 가감액과 단가 설명 문구는 새 기간에도 남으므로 최종 청구 전 확인하세요.')
    return output
  }
})()
