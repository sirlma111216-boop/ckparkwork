// Use the period and date printed inside the forms. A December file can
// contain November payroll, and a tax workbook can carry years of old tabs.
;(()=>{
  'use strict'
  const text=(s,a)=>String(s[a]?.v??'').normalize('NFKC').replace(/\s+/g,'')
  const month=m=>m[1]+'-'+m[2].padStart(2,'0')
  function scan(wb){
    const list=[]
    for(const [i,n] of wb.SheetNames.entries()){
      const s=wb.Sheets[n]
      if(!s||wb.Workbook?.Sheets?.[i]?.Hidden||/예시|샘플|견본|테스트/.test(n))continue
      if(/^(사번|사원번호)$/.test(text(s,'A6'))&&text(s,'B6')==='성명'&&text(s,'I8')==='지급합계'&&text(s,'O7')==='공제합계'&&/차인지급|실수령/.test(text(s,'O8'))){
        const caption=text(s,'H3')
        const p=caption.match(/귀속:?(\d{4})년(\d{1,2})월/),m=caption.match(/지급(?:일)?:?(\d{4}년\d{1,2}월\d{1,2}일)/)
        const date=m&&DaySales.date(m[1],wb)
        if(p&&date)list.push({type:'pay',ym:month(p),date,i})
      }
      if(text(s,'B7').includes('근로소득')&&text(s,'C8').includes('인원')&&text(s,'D8').includes('급여')&&text(s,'E8').includes('소득세')&&/주민세|지방소득세/.test(text(s,'F8'))){
        const p=text(s,'A5').match(/(?:(\d{4})년)?(1[0-2]|0?[1-9])월귀속/)
        const date=DaySales.date(s.A2?.v,wb)||DaySales.date(text(s,'A2').match(/\d{4}년\d{1,2}월\d{1,2}일/)?.[0],wb)
        if(!p||!date)continue
        const year=p[1]||Number(date.slice(0,4))-Number(+p[2]>+date.slice(5,7))
        list.push({type:'tax',ym:year+'-'+p[2].padStart(2,'0'),date,i})
      }
    }
    return list
  }
  function check(out,wb,peers,ym,day){
    out.active=true
    const sheets=scan(wb).filter(t=>t.type==='pay'&&t.ym===ym&&(t.date===day||peers.length))
    if(sheets.length!==1){out.issues.push('지급일과 귀속월이 일치하는 급여대장을 하나로 구분할 수 없습니다.');return}
    const name=wb.SheetNames[sheets[0].i]
    const book=readWageBook({...wb,SheetNames:[name]})
    if(!book||book.ym!==ym||!book.rows.length||book.incomplete||!book.total){
      out.issues.push('급여대장의 귀속월과 직원별 내역, 합계 행을 확인하세요.');return
    }
    const list=book.rows,ids=new Set(list.map(p=>p.id))
    if(ids.size!==list.length||list.some(p=>!p.id))out.issues.push('급여대장 사번 중복 또는 누락을 확인하세요.')
    const bad=list.filter(p=>!['gross','deduct','net'].every(k=>Number.isSafeInteger(p[k]))||p.gross-p.deduct!==p.net||
      ['gross','deduct'].some(k=>p.components[k].invalid||p.components[k].sum!=null&&p[k]!==p.components[k].sum))
    if(bad.length)out.issues.push('지급·공제·차인지급액을 확인하세요. 급여대장 '+bad.slice(0,6).map(p=>p.r+'행').join(', '))
    const totals={}
    for(const [k,label] of Object.entries({gross:'지급액',deduct:'공제액',net:'차인지급액',tax:'소득세',local:'지방소득세'})){
      const tax=k==='tax'||k==='local'
      const sum=list.reduce((a,p)=>a+(p[k]??0),0)
      if(!list.every(p=>{
        const c=wb.Sheets[name][p.addr[k]]
        return p.addr[k]&&c?.t!=='e'&&(Number.isSafeInteger(p[k])||tax&&!c?.f&&!c?.F&&(c?.v==null||c.v===''))
      })||!Number.isSafeInteger(sum)||book.total[k]!==sum)out.issues.push('급여대장 '+label+'의 개인별 합계와 총계 행을 확인하세요.')
      else totals[k]=sum
    }
    out.notes.push(ym+' 귀속 · 지급일 '+sheets[0].date+' · 직원 '+list.length+'명')
    if(!out.issues.length)out.notes.push('개인별 지급·공제·실수령액과 총계 일치')
    if(!peers.length)out.issues.push('같은 귀속월의 근로소득 원천세 자료를 찾지 못했습니다.')
    for(const peer of peers){
      const matches=scan(peer).filter(x=>x.ym===ym&&x.type==='tax')
      if(matches.length!==1){out.issues.push('원천세 자료의 귀속월과 시트 중복을 확인하세요.');continue}
      const s=peer.Sheets[peer.SheetNames[matches[0].i]]
      const mismatch=[['C9',list.length],['E9',totals.tax],['F9',totals.local]].filter(([a,v])=>!Number.isSafeInteger(v)||s[a]?.t==='e'||s[a]?.v!==v)
      if(mismatch.length)out.issues.push('원천세 자료의 인원·소득세·지방소득세 확인 필요 · '+mismatch.map(([a])=>a).join(', '))
      else out.notes.push('원천세 자료 '+matches[0].date+' · 인원·소득세·지방소득세 일치')
    }
    out.notes.push('실제 급여 이체와 세금 납부 여부는 별도로 확인하세요.')
  }
  self.DayPayroll={scan,check}
})()
