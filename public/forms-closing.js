// Read-only checks for local submission packages. No automatic submission.
;(()=>{
  'use strict'
  // These are checklist defaults based on the working folders, not filing rules.
  function plans(g,from,to,code){
    const rows=[]
    const add=(label,kinds,monthly,required,hint)=>rows.push({label,kinds,monthly,required,hint})
    const ledger=required=>add('경리일보',['ledger'],g===2,required,g===2?'월별 파일에서 일자별 잔액과 거래 내역을 확인합니다.':'연간 파일의 해당 기간 시트를 확인하고 무거래 월을 구분하세요.')
    const bank=required=>add('계좌별 거래내역',['bank'],false,required,'계좌별 발급 기간과 누락 계좌를 확인하세요. 기타로 분류된 은행 원장은 별도로 선택하세요.')
    const sales=required=>add('매입매출장',['sales'],false,required,'전표일자로 자료 범위를 확인합니다. 반기 장부에는 선택한 분기 외 거래가 들어갈 수 있습니다.')
    const card=()=>add('카드 청구·사용내역',['card'],true,false,'이용일과 청구월을 구분하고 취소·경비 증빙을 확인하세요.')
    const payroll=required=>add('급여대장',['payroll'],true,required,'귀속월별 최종 급여자료를 확인하고 제출용으로 요청받은 범위만 선택하세요.')
    const costs=()=>add('지출 증빙',['expense'],false,false,'미지급·분납·업무경비 내역과 결의서를 확인하세요.')
    if(code==='withholding'){
      add('원천세 표지·소득자료',['tax'],true,true,'표지의 지급·신고월과 소득 귀속월을 구분하세요. 사업·일용 소득 내역이 필요한지 확인하세요.')
      payroll(g!==3)
      add('입퇴사 변동',['staff'],true,false,'입사·퇴사 내역과 변동이 없는 달을 확인하세요.')
      if(g===2)add('간병비 사업소득 정산',['carePay'],true,true,'간병 지급내역서와 신고용 산정표를 구분하고 추가분·공제액을 확인하세요.')
      if(g===1)add('퇴직연금 부담금',['pension'],true,false,'퇴직·납입 변동이 있는 달만 해당 자료를 검토하세요.')
      add('보험료 확인자료',['insurance'],true,false,'보험료 정산 및 변동이 있는 달의 첨부 요청을 확인하세요.')
      add('이체 대조용 명단',['transfer'],true,false,'지급 합계를 확인하세요. 계좌가 포함되어 제출 필요 여부를 먼저 확인하세요.')
      return rows
    }
    if(code==='vat'){
      sales(true)
      if(g===1){
        add('관리비 부과 총괄',['feeTotal'],true,false,'부과월과 실제 검침 기간, 중도 입퇴점과 일할 합산을 확인하세요.')
        add('점포별 명세서',['feeDetail'],true,false,'총괄표와 점포 합산 차이를 확인하세요.')
      }
      if(g===2)add('수입지출내역',['monthly'],true,false,'월 수입과 지출의 결제수단별 집계를 확인하세요.')
      card();ledger(false);bank(false)
      add('추가 증빙',['other'],false,false,'장부 외 요청받은 매출·매입 증빙과 정정 내역을 선택하세요.')
      return rows
    }
    ledger(true);bank(true);sales(g===1||g===3)
    if(g===1){
      add('관리비 부과·미수 대조',['feeTotal','feeDetail'],true,false,'관리비 부과 총괄과 점포별 명세를 대조한 뒤 별도 미수관리비 표를 확인하세요.')
      add('미수·미지급·손익 보조자료',['other'],false,false,'미수관리비, 미지급금, 부채 계정별원장, 손익계산서, 업무경비 정산표가 있는지 확인하세요.')
    }else if(g===3){
      add('채권·채무·차입 보조자료',['other'],false,false,'미수금, 외상매출금, 미지급금, 가수금, 단기차입금, 대출이자, 부채 계정별원장을 확인하세요.')
    }else{
      add('월별 수입지출내역',['monthly'],true,true,'경리일보의 수입·지출 합계와 월별 장부를 대조하세요.')
      if(g===2){
        add('병원비 수납',['receipt','cash'],false,false,'환자 정보가 포함될 수 있습니다. 회계법인 요청 범위와 비식별 집계본 사용 여부를 검토하세요.')
        add('간병비 정산',['carePay'],true,false,'수납액과 지급액이 다른 항목을 구분하고 정산 조정분을 확인하세요.')
      }
      add('결산 보조자료',['other'],false,false,'채권·채무, 차입금, 잔액 증빙 등의 별도 요청을 확인하세요.')
    }
    costs();card()
    if(g!==3)payroll(false)
    add('원천세 정리',['tax'],true,false,'대상 기간에 해당하는 신고 표지와 정정 내역을 대조하세요.')
    return rows
  }
  const str=v=>String(v??'').normalize('NFKC').replace(/\s+/g,'')
  const digits=(v)=>String(v).padStart(2,'0')
  const col=i=>{let name='';for(let n=i+1;n;n=Math.floor((n-1)/26))name=String.fromCharCode((n-1)%26+65)+name;return name}
  const columns=Array.from({length:36},(_,i)=>col(i))
  const value=(s,c,i)=>s[c+i]?.v
  const month=(year,m)=>+year>=1900&&+year<10000&&+m>=1&&+m<=12?`${year}-${digits(m)}`:''
  const period=v=>{
    const a=str(v).match(/(?:^|\D)((?:19|20|21)\d\d)[년./-](\d{1,2})(?!\d)/)
    return a?month(a[1],a[2]):''
  }
  function day(v,old=false){
    if(typeof v==='number'&&v>=10000&&v<200000)
      return new Date((Math.floor(v)+(old?1462:0))*86400000+Date.UTC(1899,11,30)).toISOString().slice(0,10)
    const m=String(v??'').trim().match(/^(\d{4})[년./-]\s*(\d{1,2})[월./-]\s*(\d{1,2})(?:\s|$|일|T)/)||
      str(v).match(/^(\d{4})(\d{2})(\d{2})$/)
    if(!m)return ''
    const ym=month(m[1],m[2])
    if(!ym||+m[3]<1||+m[3]>new Date(Date.UTC(+m[1],+m[2],0)).getUTCDate())return ''
    return ym+'-'+digits(m[3])
  }
  function months(from,to){
    const a=[]
    let cur=from
    while(cur&&cur<=to&&a.length<120){
      a.push(cur)
      const y=+cur.slice(0,4),m=+cur.slice(5)
      cur=month(y+(m===12?1:0),m%12+1)
    }
    return a
  }
  function number(v){
    let s=str(v).replace(/[,₩원]/g,'')
    if(/^\([\d.]+\)$/.test(s))s='-'+s.slice(1,-1)
    if(s==='-')return 0
    return /^[+-]?\d+(?:\.\d+)?$/.test(s)&&Number.isFinite(+s)?+s:null
  }
  function header(sheet,n,tests){
    for(let i=1;i<=Math.min(n,25);i++){
      const fields=columns.map(c=>str(value(sheet,c,i)))
      const by={i}
      for(const [name,re] of Object.entries(tests))by[name]=columns[fields.findIndex(v=>re.test(v))]
      if(by.day&&by.amount&&by.base&&by.vat)return by
    }
  }
  const empty=()=>({issues:[],notes:[],stats:[]})
  function addIssue(out,prefix,rows){
    if(rows.length)out.issues.push(`${prefix} ${rows.length}건 · ${rows.slice(0,4).join(', ')}${rows.length>4?' 외':''}`)
  }
  function inspectSales(books,scope,out){
    const types={day:/^(전표일자|전표일|거래일자|거래일|일자|작성일자|날짜)$/,kind:/^(구분|매입.?매출구분)$/,
      base:/^(공급가액|공급가)$/,vat:/^(부가가치세|부가세|세액)$/,amount:/^(합계금액|합계액|합계|총액)$/,
      partner:/^(거래처명|거래처|상호)$/,seq:/^(번호|전표번호)$/}
    const found=new Set(),keys=new Set(),diff=[],absent=[],unclear=[],dup=[],other=[]
    const totals={매입:[0,0,0,0],매출:[0,0,0,0]}
    let hits=0,rows=0,extra=0,first='',last=''
    for(const {s,n,label,name} of books){
      const h=header(s,n,types)
      if(!h)continue
      hits++
      for(let i=h.i+1;i<=n;i++){
        const v=k=>h[k]?value(s,h[k],i):null
        const labelAt=label+' '+h.day+i, d=day(v('day'),scope.old)
        const [base,vat,total]=['base','vat','amount'].map(k=>number(v(k)))
        if(!d){
          const marker=str(v('day'))+str(v('partner'))
          if(/합계|총계|소계|월계|누계|집계|기간계|구분계|분기계|연계|당기계|과표계|^계$/.test(marker))continue
          if((base!=null||total!=null)&&(str(v('seq'))||/^\d/.test(marker)||!marker||!str(v('day'))))unclear.push(labelAt)
          continue
        }
        const ym=d.slice(0,7)
        if(!first||first>d)first=d
        if(last<d)last=d
        if(ym<scope.from||ym>scope.to){extra++;continue}
        rows++;found.add(ym)
        const type=str(v('kind'))||name
        const direction=/매출/.test(type)&&!/매입/.test(type)?'매출':/매입/.test(type)&&!/매출/.test(type)?'매입':''
        if(!direction)other.push(labelAt)
        if(base==null||total==null||vat==null||h.partner&&!str(v('partner')))absent.push(labelAt)
        if(base!=null&&vat!=null&&total!=null&&Math.abs(base+vat-total)>0.00001)diff.push(label+' '+h.amount+i)
        const t=totals[direction]
        if(t){t[0]++;t[1]+=base??0;t[2]+=vat??0;t[3]+=total??0}
        const signature=JSON.stringify([d,direction,str(v('seq')),str(v('partner')),base,vat,total])
        if(keys.has(signature))dup.push(labelAt)
        keys.add(signature)
      }
    }
    if(!hits){out.issues.push('전표일자·공급가액·부가세·합계가 있는 매입매출장 표를 찾지 못했습니다.');return}
    out.stats.push(['기간 내 전표',rows,'건'],['합계 차이',diff.length,'건'])
    for(const [k,[n,b,v,t]] of Object.entries(totals)){
      out.stats.push([k+' 건수',n,'건'],[k+' 공급가액',b,'원'],[k+' 세액',v,'원'],[k+' 합계',t,'원'])
    }
    if(first)out.notes.push(`전체 전표일자 ${first} ~ ${last}. 집계 행을 제외한 전표만 비교했습니다.`)
    if(!rows)out.issues.push('선택한 기간 안에 유효한 전표를 찾지 못했습니다.')
    if(extra)out.issues.push(`기간 밖의 전표가 ${extra}건 있습니다. 원본 전체를 담기 전에 제출 범위를 확인하세요.`)
    const missing=scope.expected.filter(m=>!found.has(m))
    if(rows&&missing.length)out.notes.push(`기간 중 전표가 없는 달 · ${missing.join(', ')}. 무거래 월이나 별도 파일인지 확인하세요.`)
    addIssue(out,'공급가액 + 세액과 합계가 다른 전표',diff)
    addIssue(out,'공급가액·세액·합계 또는 거래처 확인',absent)
    addIssue(out,'유효한 전표일자 확인',unclear)
    addIssue(out,'매입·매출 구분 확인',other)
    addIssue(out,'동일 전표 후보',dup)
    if(absent.length||other.length)out.notes.push('빈 금액은 합산에서 제외했습니다. 구분을 판별하지 못한 거래는 매입·매출 합계에 포함하지 않았습니다.')
  }

  function ledgerHeader(s,n){
    for(let i=1;i<=Math.min(12,n);i++){
      const h=columns.map(c=>str(value(s,c,i))),deposit=h.indexOf('수입'),expense=h.indexOf('지출')
      const isBalance=t=>/^(전일|전월|금일|당일|당월|기초|기말)?잔액$/.test(t)
      const previous=h.findIndex((t,j)=>j<deposit&&isBalance(t))
      const current=h.findIndex((t,j)=>j>expense&&isBalance(t))
      if(previous>=0&&deposit>previous&&expense>deposit&&current>expense){
        return {i,letters:[previous,deposit,expense,current].map(k=>columns[k])}
      }
    }
  }
  function inspectLedger(books,scope,out){
    let hit=0,validated=0,dates=0,beyond=0,unknown=0
    const found=new Set(),differences=[],missing=[],mismatch=[],emptyMonths=[],otherMonth=[]
    const transfers=new Map()
    for(const {s,n,label,name} of books){
      const h=ledgerHeader(s,n)
      if(!h)continue
      hit++
      const date=day(s.D3?.v,scope.old)
      const head=period(s.A5?.v),tab=period(name),mmdd=str(name).match(/^(\d{1,2})[./-](\d{1,2})$/)
      const ym=date.slice(0,7)||tab||head
      if(!ym){unknown++;continue}
      if((head&&head!==ym)||(tab&&tab!==ym)||(mmdd&&date&&digits(mmdd[1])+'-'+digits(mmdd[2])!==date.slice(5)))mismatch.push(label)
      if(ym<scope.from||ym>scope.to){beyond++;continue}
      found.add(ym);dates++
      const [before,inflow,outflow,after]=h.letters
      let checked=0
      for(let i=h.i+1;i<=Math.min(n,h.i+40);i++){
        const field=c=>s[c+i]
        if(/^(구분|전표일자|일자|날짜)$/.test(str(s['A'+i]?.v))||/^(내역|금액)$/.test(str(field(inflow)?.v)))break
        const input=h.letters.map(c=>value(s,c,i))
        if(!input.some(v=>str(v)))continue
        const f=field(after)?.f||''
        if(/SUM\(/i.test(f)||/소계|합계|총계/.test(str(s['A'+i]?.v)))continue
        const normalized=f.replace(/[ $\(\)]/g,'').toUpperCase()
        if(f&&normalized!==`${before}${i}+${inflow}${i}-${outflow}${i}`&&normalized!==`${before}${i}-${outflow}${i}+${inflow}${i}`)continue
        const [prev,inc,exp,now]=input.map(number)
        const where=label+' '+after+i
        if(prev==null||now==null||(str(input[1])&&inc==null)||(str(input[2])&&exp==null)){
          if(input.some(v=>number(v)!=null))missing.push(where)
          continue
        }
        validated++;checked++
        if(Math.abs(prev+(inc??0)-(exp??0)-now)>0.00001)differences.push(where)
        const account=str(s['A'+i]?.v)
        if(account&&!/계\(/.test(account)){
          if(!transfers.has(account))transfers.set(account,[])
          transfers.get(account).push({period:date||ym,before:prev,after:now,where:label+' '+before+i})
        }
      }
      if(!checked)emptyMonths.push(label)
      if(!date){
        let dayCol='',amountCol=''
        for(let i=h.i+1;i<=Math.min(n,5000);i++){
          if(str(s['C'+i]?.v)==='날짜'){
            dayCol='C'
            amountCol=columns.find(c=>str(value(s,c,i))==='금액')
            continue
          }
          const v=dayCol&&value(s,dayCol,i)
          if(!v||amountCol&&!number(value(s,amountCol,i)))continue
          const d=day(v,scope.old)
          if(d&&d.slice(0,7)!==ym)otherMonth.push(label+' '+dayCol+i)
        }
      }
    }
    if(!hit){out.issues.push('잔액·수입·지출 머리글이 있는 경리일보 시트를 찾지 못했습니다.');return}
    const rollover=[]
    for(const list of transfers.values()){
      list.sort((a,b)=>a.period.localeCompare(b.period))
      for(let i=1;i<list.length;i++){
        const old=list[i-1],current=list[i]
        if(old.period===current.period||old.period.length!==current.period.length)continue
        if(old.period.length===7&&months(old.period,current.period).length!==2)continue
        if(Math.abs(old.after-current.before)>0.00001)rollover.push(current.where)
      }
    }
    out.stats.push(['기간 내 경리일보',dates,'장'],['잔액 검산',validated,'행'],['잔액 차이',differences.length,'행'],['이월 확인',rollover.length,'행'])
    if(found.size)out.notes.push(`대상 월 · ${[...found].sort().join(', ')}. 전일 잔액 + 수입 − 지출을 금일 잔액과 대조했습니다. 수입·지출 공란은 0으로 계산합니다.`)
    if(!validated)out.issues.push('해당 기간에 계산할 수 있는 잔액 행이 없습니다.')
    if(unknown)out.issues.push(`날짜 또는 월을 알 수 없는 경리일보 ${unknown}장은 검산에서 제외했습니다.`)
    if(beyond)out.issues.push(`선택한 기간 밖의 경리일보가 ${beyond}장 포함됩니다. 제출 범위를 확인하세요.`)
    addIssue(out,'거래일과 시트 월이 다른 행',otherMonth)
    const notFound=scope.expected.filter(m=>!found.has(m))
    if(notFound.length&&scope.g!==2)out.issues.push(`해당 파일에 경리일보 월 시트가 없습니다 · ${notFound.join(', ')}. 무거래 월·별도 파일 여부를 확인하세요.`)
    addIssue(out,'일자·표제와 시트 표기가 다른 곳',mismatch)
    addIssue(out,'검산 가능한 행이 없는 시트',emptyMonths)
    addIssue(out,'잔액 계산 차이',differences)
    addIssue(out,'기초·기말 잔액 또는 입출금 확인',missing)
    addIssue(out,'동일 계정의 직전 기록과 이월액 차이 후보',rollover)
    if(rollover.length)out.notes.push('계정명이 같은 인접 기록을 대조했습니다. 누락일, 계좌 변경, 전기 조정을 확인하세요.')
  }
  function inspect(wb,kind,{g,from,to,code}){
    const out=empty(),scope={g,from,to,expected:months(from,to),old:!!wb.Workbook?.WBProps?.date1904}
    const ref=[],marks=new Set(),periods=new Set(),books=[]
    let tooLarge=0,filled=false
    for(const [idx,name] of wb.SheetNames.entries()){
      const s=wb.Sheets[name]
      if(!s?.['!ref'])continue
      const label=`${idx+1}번 시트`,n=Number(s['!ref'].match(/(\d+)$/)?.[1])||0
      if(n>100000)tooLarge++
      books.push({label,s,n:Math.min(n,100000),name})
      const ym=period(name)
      if(ym)periods.add(ym)
      for(const addr in s){
        if(addr.startsWith('!'))continue
        const c=s[addr]
        if(c?.v!==undefined||c?.f)filled=true
        if(c?.t==='e'||c?.f?.includes('#REF!'))ref.push(label+' '+addr)
        if(!/^[A-H][1-3]$/.test(addr)||c?.t!=='s')continue
        const text=str(c.v)
        const titleMonth=period(text)
        if(titleMonth)periods.add(titleMonth)
        if(text.length>100||!/경리일보|지급|결산|회계|급여|신고|거래내역|년|회사명|사업장명/.test(text))continue
        if(/아키디[컬칼]/.test(text))marks.add(3)
        else if(/상가/.test(text))marks.add(1)
        else if(/병원/.test(text))marks.add(2)
      }
    }
    if(!filled)out.issues.push('읽을 수 있는 셀 또는 수식이 없습니다.')
    if(tooLarge)out.issues.push('10만 행을 넘는 시트는 앞 10만 행까지만 검산했습니다.')
    if(g&&marks.size&&!marks.has(g))out.issues.push('표제에서 추정한 사업장이 선택한 사업장과 다릅니다. 원본을 확인하세요.')
    if(!marks.size)out.notes.push('표제에서 사업장을 확인할 수 없습니다. 등록한 사업장이 맞는지 확인하세요.')
    if(marks.size>1)out.notes.push('두 개 이상의 사업장이 표제에 있습니다. 제출할 자료 범위를 확인하세요.')
    addIssue(out,'참조 오류 또는 계산 오류가 있는 셀',ref)
    if(kind==='sales')inspectSales(books,scope,out)
    else if(kind==='ledger')inspectLedger(books,scope,out)
    else{
      out.stats.push(['본문 시트',books.length,'장'],['수식·계산 오류',ref.length,'셀'])
      if(periods.size&&!Array.from(periods).some(x=>x>=from&&x<=to)){
        out.issues.push('시트명·표제에서 확인한 월이 선택한 기간과 다릅니다. 귀속월·신고월을 확인하세요.')
      }else if(!periods.size)out.notes.push('시트명·표제에서 연월을 확인할 수 없습니다. 자료의 기준 기간을 직접 확인하세요.')
      else if(Array.from(periods).some(x=>x<from||x>to))out.notes.push('다른 달의 표기가 함께 있습니다. 과거 시트나 참고 기간을 확인하세요.')
    }
    if(code==='withholding'||['staff','payroll','transfer','receipt','carePay','bank'].includes(kind))
      out.notes.push('개인정보·계좌번호가 있는지와 제출이 필요한 항목인지 확인하세요.')
    return out
  }
  self.ClosingChecks={plans,inspect}
})()
