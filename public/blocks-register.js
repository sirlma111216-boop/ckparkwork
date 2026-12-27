// Printed registers and returns. Only navigate to physical data cells
// under matching captions, never to a signature, tax ID or subtotal.
;(()=>{
  'use strict'
  function detect({ws,first,last,value,kind,block,groups,writable}){
    const has=(c,r)=>!!ws[c+r]&&writable(c,r)
    const serial=r=>/^\d{1,6}$/.test(value('A',r))
    const numeric=(c,r)=>has(c,r)&&/^(?:-?[\d,]+(?:\.\d+)?)?$/.test(value(c,r))
    const stop=/^(?:소계|합계|총계|누계|계|비고|제목|성명|확인|서명|수령확인|※.*)$/
    const end=Math.min(first+20,last-1)
    for(let h=first;h<=end;h++){
      const b=value('B',h),c=value('C',h),d=value('D',h),e=value('E',h)
      if(!/^no\.?$/i.test(value('A',h)))continue
      // Each printed page repeats the header. The second line of a
      // certificate header is for approvals, not a record.
      const doc=/^(접수|발송|발급)일자$/.test(b)&&/^(문서번호|발신처|수신처|발송처|대상자)$/.test(c)&&d==='제목'&&/^(담당부서|담당자|비고)$/.test(e)
      const issue=/^발[행급]번호$/.test(b)&&c==='발급일'&&d==='소속'&&e==='이름'&&value('G',h)==='결재'
      if(!doc&&!issue)continue
      const cols=doc?(e==='담당부서'?['B','D','E']:['B','D']):['C','D','J']
      const add=block(doc?'문서 '+b.slice(0,2)+'대장':'증명서 발급대장',doc?'B':'C')
      let active=false
      for(let r=h;r<=last;r++){
        if(value('B',r)===b&&value('D',r)===d&&value('E',r)===e){
          active=true
          if(issue)r++
          continue
        }
        if(!active)continue
        if((!serial(r)&&value('A',r))||!cols.every(k=>ws[k+r])||cols.some(k=>stop.test(value(k,r)))){
          active=false
          continue
        }
        if(!serial(r)&&!cols.slice(0,2).every(k=>has(k,r)))continue
        add(r,cols.filter(k=>has(k,r)),doc?['D']:['C'],'D')
      }
      return groups
    }
    if(kind==='payroll'){
      const receipt=block('수령 확인')
      for(let h=first;h<last;h++){
        if(value('B',h)!=='성명'||value('C',h)!=='수령확인'||value('D',h)!=='비고')continue
        for(let r=h+1;r<=last&&serial(r)&&value('B',r);r++){
          if(has('C',r)&&!stop.test(value('C',r)))receipt(r,['C','D'].filter(c=>has(c,r)),['C'],'C')
        }
      }
      if(groups.length)return groups
    }
    // Tax templates place the total *before* their detail area. Some
    // SUM ranges extend past the last formatted row of the actual sheet.
    for(let h=first;h<=end;h++){
      let title,cols,total,focus
      if(value('H',h)==='건수'&&value('I',h)==='금액'){
        const donation=value('A',h)==='기부자'&&value('G',h)==='유형코드'
        const medical=value('H',h-1)==='지급내역'&&value('G',h)==='의료증빙코드'
        if(!donation&&!medical)continue
        total=h+(donation?3:2)
        if(value('E',total)!=='합계')continue
        title=donation?'기부금 명세 · 건수와 금액':'의료비 지급내역 · 건수와 금액'
        cols=['H','I']
        focus='I'
      }else if(value('A',h+1)==='합계'){
        const split=value('A',h)==='월'&&value('B',h)==='일'
        const [count,amount,tax,item]=split?['F','G','H','I']:['E','F','G','H']
        if(!split&&!/^작성일자/.test(value('A',h)))continue
        if(value(count,h)!=='매수'||value(amount,h)!=='공급가액'||value(tax,h)!=='부가세')continue
        if(!/^(매출|사용)과목$/.test(value(item,h)))continue
        title=value(item,h)==='매출과목'?'매출 명세':'매입 명세'
        total=h+1
        cols=[count,amount,tax]
        focus=amount
      }else continue
      const add=block(title)
      for(let r=total+1;r<=last;r++){
        if(!cols.every(c=>ws[c+r])||['A','B','E',...cols].some(c=>stop.test(value(c,r))))break
        const inputs=cols.filter(c=>numeric(c,r))
        if(inputs.length)add(r,inputs,inputs,focus)
      }
      return groups
    }
    if(kind==='attendance'){
      attendance({ws,first,last,value,block,groups},has)
      if(groups.length)return groups
      // Two independent month calendars, both without column headers.
      // Require a dated weekday series plus clock pairs as evidence.
      const day=(c,r)=>/^\d{5}$/.test(value(c,r))
      const clock=t=>/^(?:[01]?\d|2[0-3]):[0-5]\d$/.test(t)
      const rows=[]
      let pairs=0
      for(let r=first;r<=last;r++){
        if(!day('A',r)&&!day('G',r))continue
        for(const [date,week,start,finish] of ['ABCD','GHIJ']){
          if(!day(date,r)||!/^[월화수목금토일]$/.test(value(week,r)))continue
          const a=value(start,r),b=value(finish,r)
          if(clock(a)&&clock(b))pairs++
          if((!a||clock(a)||/^(?:연차|반차|휴가)$/.test(a))&&(!b||clock(b))&&has(start,r)&&has(finish,r)){
            rows.push([date,r,start,finish])
          }
        }
      }
      if(pairs>=3&&rows.some(x=>x[0]==='A')&&rows.some(x=>x[0]==='G')){
        for(const date of ['A','G']){
          const add=block('출퇴근 시간 · '+(date==='A'?'왼쪽':'오른쪽'),date)
          for(const [c,r,start,finish] of rows)if(c===date)add(r,[start,finish],[start,finish],start)
        }
      }
    }
    return groups
  }
  function attendance({ws,first,last,value,block,groups},has){
    const col=XLSX.utils.encode_col
    const clock=(c,r)=>{
      const v=ws[c+r]?.v
      return typeof v==='number'?v>0&&v<1:/^(?:[01]?\d|2[0-3]):[0-5]\d(?::[0-5]\d)?$/.test(value(c,r))
    }
    const addTimes=(title,date,start,finish,rows)=>{
      const add=block(title,date),before=groups.length
      for(const r of rows){
        const cols=[start,finish].filter(c=>has(c,r)&&(!value(c,r)||clock(c,r)))
        if(cols.length)add(r,cols,cols,start)
      }
      for(const g of groups.slice(before))g.timeColumns=g.inputs
    }
    // Some exports were sorted together with their header. Only use
    // explicitly labelled punch pairs and dated records, not staff IDs.
    for(let h=first;h<=last;h++){
      if(value('H',h)!=='출근일자'||value('I',h)!=='출근시간'||value('J',h)!=='퇴근시간')continue
      const rows=[]
      for(let r=first;r<=last;r++)if(/^\d{5}$/.test(value('H',r))&&(clock('I',r)||clock('J',r)))rows.push(r)
      if(rows.length)addTimes('출퇴근 기록','H','I','J',rows)
      return
    }
    // A holiday name in parentheses is part of the calendar day.
    for(let h=first;h<=Math.min(12,last);h++){
      const week=[...'ABCDEFG']
      if(week.map(c=>value(c,h)).join('')!=='일월화수목금토')continue
      const dates=[]
      for(let r=h+1;r<Math.min(last,h+13);r+=2)for(const c of week){
        const day=value(c,r).match(/^(\d{1,2})(?:\([가-힣·]{1,12}\))?$/)
        if(day&&+day[1]===dates.length+1&&dates.length<31)dates.push([c,r])
      }
      if(dates.length<28)continue
      for(const c of week){
        const add=block('근무표 · '+value(c,h)+'요일',c,-1)
        for(const [day,r] of dates)if(day===c&&has(c,r+1))add(r+1,[c],[c],c)
      }
      return
    }
    // Department timecards repeat a triplet (in, out, status) per
    // employee and sometimes repeat the entire calendar horizontally.
    const width=Math.min(80,XLSX.utils.decode_range(ws['!ref']).e.c+1)
    for(let j=0;j<width-4&&groups.length<48;j++){
      const date=col(j),week=col(j+1)
      for(let r=first;r<=Math.min(12,last-6);r++){
        if(value(date,r)!=='1'||!/^[일월화수목금토]$/.test(value(week,r)))continue
        const rows=[]
        for(let n=r;n<=Math.min(last,r+30);n++){
          if(+value(date,n)!==n-r+1||!/^[일월화수목금토]$/.test(value(week,n)))break
          rows.push(n)
        }
        if(rows.length<7)continue
        for(let i=j+2;i+2<width;i+=3){
          const a=col(i),b=col(i+1),status=col(i+2)
          if(value(a,r)==='1'&&/^[일월화수목금토]$/.test(value(b,r)))break
          if(!value(a,r-1)||rows.filter(n=>clock(a,n)&&clock(b,n)).length<2)continue
          if(!rows.some(n=>/^[●■▲▣○]$/.test(value(status,n))))continue
          addTimes('출퇴근 시간 · '+a+'–'+b+'열',date,a,b,rows)
        }
        break
      }
    }
  }
  self.RegisterBlocks={detect}
})()
