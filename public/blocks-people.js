// Recognize older personnel forms after the normal field mapper has found
// no entries. These are navigation hints, never a reason to clear or copy.
;(()=>{
  'use strict'
  const {encode_col,decode_col}=XLSX.utils
  const stop=/^(?:(?:소|합|총|누|월|일|중간|지급|공제|정산)?계|합계금액|총합계|계속|[※＊*].*)$/
  const family=/^(payroll|staff|tax|attendance|insurance|careWork|carePay|pension|transfer)$/
  function detect({kind,ws,first,last,value:v,groups,block,writable}){
    if(!family.test(kind)||!ws||ws['!protect'])return groups
    const cols=Array.from({length:54},(_,i)=>encode_col(i))
    const refs=new Map()
    const visible=(c,r)=>!ws['!rows']?.[r-1]?.hidden&&!ws['!cols']?.[decode_col(c)]?.hidden
    const formula=(c,r)=>ws[c+r]?.f&&!ws[c+r]?.F&&ws[c+r]?.t!=='e'
    const numeric=(c,r)=>typeof ws[c+r]?.v==='number'||/^[+-]?[\d,]+(?:\.\d+)?$/.test(v(c,r))
    function reference(title,c,r){
      if(!formula(c,r)||!visible(c,r)||r<first||r>last)return
      const i=decode_col(c)
      if((ws['!merges']||[]).some(({s,e})=>s.r<=r-1&&r-1<=e.r&&s.c<=i&&i<=e.c&&(i!==s.c||r-1!==s.r)))return
      const k=title+'|'+c
      if(!refs.has(k))refs.set(k,{inferred:true,role:'reference',readOnly:true,title,rows:[],inputs:[c],keys:[c],focus:c})
      refs.get(k).rows.push(r)
    }
    const find=(r,re)=>cols.filter(c=>re.test(v(c,r)))
    const adds=new Map()
    function add(title,r,fields,keys,focus,day){
      const id=title+'|'+(day||'')
      if(!adds.has(id))adds.set(id,block(title,day))
      adds.get(id)(r,fields,keys,focus)
    }
    // Pay slips are often tiled horizontally and print amounts from another
    // sheet. Never turn the formula output, employee ID or name into an input.
    if((kind==='payroll'||kind==='tax')&&[7,8,9].some(r=>find(r,/^성명$/).length)){
      for(let r=first;r<=Math.min(last-13,1200);r++){
        for(let j=0;j<47;j+=1){
          const a=cols[j],b=cols[j+7]
          if(v(a,r)!=='성명'||v(b,r)!=='부서'||v(a,r+1)!=='직급'||v(b,r+1)!=='입사일')continue
          if(v(b,r+11)==='공제합계')reference('급여명세서 · 차인지급액',b,r+12)
        }
      }
    }
    if(kind==='attendance'&&[5,6,7,8].some(r=>find(r,/^지각$/).length>1)){
      for(let r=first;r<=Math.min(last-1,900);r++){
        const columns=find(r,/^지각$/).filter(c=>v(c,r+1)==='조퇴')
        if(columns.length<2)continue
        for(const c of columns){
          const out=encode_col(decode_col(c)+1)
          reference('근태 요약 · 지각',out,r)
          reference('근태 요약 · 조퇴',out,r+1)
        }
      }
    }
    // Fixed columns in legacy forms are used only after their own headings
    // coincide. A second row of headers or a subtotal never counts as a person.
    function band(title,from,to,fields,match,day){
      for(let r=Math.max(first,from);r<=Math.min(to,last);r++){
        if(!match(r)||ws['!rows']?.[r-1]?.hidden)continue
        const inputs=fields.filter(c=>writable(c,r)&&(!v(c,r)||numeric(c,r)))
        if(inputs.length)add(title,r,inputs,inputs,inputs[0],day)
        else for(const c of fields)if(formula(c,r)){reference(title,c,r);break}
      }
    }
    const number=(c,r)=>numeric(c,r)&&!formula(c,r)
    const numbered=r=>number('A',r)
    // Calendar attendance forms use a date row followed by a shift row.
    // Each weekday has its own date cell, so offsets vary by column.
    if(kind==='attendance'){
      for(let h=first;h<=Math.min(12,last);h++){
        if(cols.slice(0,7).map(c=>v(c,h)).join('')!=='일월화수목금토')continue
        let n=0
        const dates=[]
        for(let r=h+1;r<Math.min(last,h+13);r+=2)for(const c of cols.slice(0,7)){
          if(Number(v(c,r))===n+1&&n<31){dates.push([c,r]);n++}
        }
        if(n>=28)for(const [c,r] of dates){
          const id='day'+c
          if(!adds.has(id))adds.set(id,block('근무표 · '+v(c,h)+'요일',c,-1))
          adds.get(id)(r+1,[c],[c],c)
        }
      }
      for(let h=first;h<Math.min(last,100);h++)if(v('C',h)==='발급일'&&v('E',h)==='이름'&&v('J',h)==='비고'){
        for(let r=h+2;r<=Math.min(h+16,last)&&numbered(r);r++)add('증명서 발급일',r,['C','J'],['C'],'C','C')
      }
      if(v('A',1).includes('근태특이사항')&&v('A',2)==='일자'&&v('B',2)==='내용'){
        for(let r=3;r<=last;r++){
          if(stop.test(v('A',r))||stop.test(v('B',r)))break
          if(!v('A',r)&&!v('B',r))continue
          if(v('A',r)&&!/^\d/.test(v('A',r)))continue
          add('근태 특이사항',r,['B'],['B'],'B','A')
        }
      }
      if(v('G',1)==='근태일시'&&v('H',2)==='출근일자'&&v('I',2)==='출근시간'){
        const fields=find(2,/^(출근시간|퇴근시간)$/)
        for(let r=3;r<=last;r++)if(/^\d/.test(v('H',r)))add('출퇴근 시간',r,fields,fields,'I','H')
      }
    }
    const months=cols.slice(1,13)
    if(kind==='payroll'&&months.every((c,i)=>v(c,1).replace(/월$/,'')===String(i+1))){
      const title=v('N',1)==='납부총액'?'월별 납부액':'월별 급여 내역'
      band(title,2,last,months,r=>!stop.test(v('A',r))&&months.some(c=>number(c,r)))
    }
    if(kind==='payroll'&&v('B',3)==='1월'&&v('B',4)==='1월'&&v('B',5)==='2월')
      band('월별 금액',3,last,['C'],r=>/^([1-9]|1[012])월$/.test(v('B',r))&&number('C',r))
    if(kind==='transfer'&&v('G',1)==='급여'&&v('G',2)==='급여')
      band('급여 이체액',1,last,['C'],r=>v('G',r)==='급여'&&number('C',r)&&!!v('B',r))
    if(kind==='carePay'&&v('J',2)==='세금신고액'&&v('K',2)==='세금공제후')
      band('간병비 신고·공제',3,last,['J','K'],r=>number('J',r)&&number('K',r))
    if(kind==='carePay'&&v('B',2)==='병실'&&v('C',2)==='성명'&&v('D',2)==='근무일자'){
      for(let r=3;r<=last;r++)if(v('C',r)&&/^\d/.test(v('D',r)))add('간병 근무일자',r,['D'],['D'],'D')
    }
    if(v('A',3)==='구분'&&v('B',3)==='금액'&&v('A',4)==='총급여')
      band('연말정산 금액',4,last,['B'],r=>!!v('A',r)&&!stop.test(v('A',r))&&number('B',r))
    if(kind==='tax'&&v('B',1)==='성명'&&v('E',1)==='환급금액')
      band('환급 세액',2,last,['C','D','E'],r=>numbered(r)&&!!v('B',r))
    if(v('A',1).includes('퇴직급여')&&v('A',10)==='일수'&&v('A',11)==='임금내역'&&v('A',17)==='합계'){
      const periods=['C','E','G','I'].filter(c=>number(c,9)||number(c,10))
      if(periods.length)band('중간정산 · 임금내역',10,16,periods,r=>!!(v('A',r)||v('B',r)))
    }
    if(v('A',3)==='인적사항'&&v('C',4)==='성명'&&v('D',4)==='기본급'&&v('M',6)==='차인지급액'){
      band('기본급·수당',8,last,['D','E','F','G','H'],r=>numbered(r)&&!!v('C',r)&&!stop.test(v('C',r)))
      band('보험료·세금',8,last,['J','K'],r=>numbered(r)&&!!v('C',r)&&!stop.test(v('C',r)))
    }
    if(v('A',1)==='사원코드'&&v('B',1)==='사원명'&&v('E',2)==='기본급'){
      const pay=find(2,/^(기본급|상여|제수당|시간외수당)$/)
      const deduct=find(2,/^(국민연금|건강보험|고용보험|소득세|지방소득세)$/)
      const row=r=>!!v('A',r)&&!!v('B',r)&&!stop.test(v('A',r))&&!stop.test(v('B',r))
      band('기본급·상여',3,last,pay,row)
      band('보험료·세금',3,last,deduct,row)
    }
    if(v('J',1)==='총급여'&&v('V',1)==='종합소득과세표준'){
      // This export stacks names, codes and personal identifiers in the same
      // columns, using a different amount on each physical line.
      const headerEnd=v('J',2)==='총급여'?6:3
      band('연말정산 · 총급여',headerEnd+1,last,['J'],r=>numbered(r)&&number('J',r))
    }
    if(v('C',1)==='성명'&&v('E',1)==='보험료부과구분'&&v('I',2)==='연간보수총액'){
      const fields=find(2,/^연간보수총액$/)
      band('연간 보수총액',3,last,fields,r=>numbered(r)&&!!v('C',r)&&v('C',r)!=='성명')
    }
    if(kind==='tax'){
      for(const h of [3,4]){
        if(v('A',1).includes('연말정산자료제출여부')&&v('C',h)==='성명'&&v('D',h+1)==='소득공제신고서'){
          for(let r=h+2;r<=last;r++)if(numbered(r)&&v('C',r))add('연말정산 자료 제출 여부',r,['D','E','F'],['D','E','F'],'D')
        }
        for(const [name,form,no] of [['B','D','A'],['H','J','G'],['D','E','A'],['J','K','G']]){
          if(v(name,h)!=='성명'||v(form,h)!=='신고서')continue
          for(let r=h+1;r<=last;r++)if(number(no,r)&&v(name,r))
            add('연말정산 신고서',r,[form],[form],form)
        }
      }
      if(v('A',1)==='연말정산수정사항'&&v('B',3)==='사원명'){
        for(let r=4;r<=last;r++)if(numbered(r)&&v('B',r))
          add('연말정산 수정사항',r,['C','D'],['C','D'],'C')
      }
    }
    if(kind==='staff'&&v('B',2)==='이름'&&v('C',2)==='은행'&&v('D',2)==='계좌번호'){
      for(let r=3;r<=last;r++)if(numbered(r)&&v('B',r))add('직원별 은행',r,['C'],['C'],'C')
    }
    if(kind==='payroll'){
      if(v('B',4)==='급여'&&v('D',9)==='재수당'&&v('E',16)==='합계'&&number('C',4))
        add('급여 산정 기준',4,['C'],['C'],'C')
      if(v('A',18)==='구분'&&v('A',19)==='연차일수'&&v('A',22)==='연차휴가시간'){
        const fields=cols.filter(c=>number(c,19)&&formula(c,22))
        if(fields.length)add('연차일수',19,fields,fields,fields[0])
      }
    }
    if(kind==='attendance'&&v('G',1)==='근무일자'&&v('H',1)==='근무일명칭'&&v('I',1)==='출근'){
      const fields=v('J',1)==='퇴근'?['I','J']:['I']
      for(let r=2;r<=last;r++)if(numbered(r)&&/^\d/.test(v('G',r)))
        add('출근 기록',r,fields,fields,'I','G')
    }
    if(v('B',4)==='성명'&&v('E',4)==='산정액'&&v('F',5)==='소득세'&&v('G',5)==='주민세')
      band('간병비 산정액',6,last,['E'],numbered)
    if(v('A',4)==='지급월'&&v('B',4)==='간병료'&&v('F',4)==='순지급액')
      band('간병료',5,last,['B'],r=>/^\d/.test(v('A',r)))
    if(v('B',2)==='간병발생금'&&v('A',2)==='년월'){
      const fields=find(2,/^간병발생금$/)
      band('월별 간병발생금',3,14,fields,r=>/^\d/.test(v('A',r)))
    }
    if(v('B',3)==='병실'&&v('C',3).includes('일당')&&v('D',3).includes('일당'))
      band('병실별 간병인 일당',4,last,['C','D'],r=>/^\d/.test(v('B',r)))
    if(v('A',4)==='병실'&&v('C',4)==='간병인일당'&&v('C',5)==='세금공제전')
      band('간병인 일당',7,last,['C','D','E','F','G','H'],r=>/^\d/.test(v('A',r)))
    if(v('C',3)==='년도'&&v('H',4)==='인당간병비')
      band('인당 간병비',5,last,['E','H'],r=>number('C',r))
    for(let h=1;h<=Math.min(last,48);h++){
      if(v('A',h)==='병실'&&v('B',h)==='간병인'&&find(h,/^현재간병료$/).length){
        const cols=find(h,/^(현재간병료|조정간병료|최종간병료)$/)
        band('간병료 조정',h+1,last,cols,r=>/^\d/.test(v('A',r)))
      }
      if(v('B',h)==='구분'&&v('E',h)==='금액'&&v('F',h)==='비고')
        band('지급 금액',h+1,h+20,['E'],r=>number('E',r)&&!stop.test(v('B',r)))
      if(v('C',h)==='총급여'&&v('D',h+1)==='소득세'&&v('E',h+1)==='지방소득세')
        band('연말정산 세액',h+2,last,['C','D','E'],r=>numbered(r)&&!!v('B',r))
      if(v('F',h)==='구분'&&v('M',h)==='금액'&&v('T',h)==='비고'&&v('F',h+1)==='건강보험료')
        band('보험료·세금',h+1,h+8,['M'],r=>!!(v('F',r)||v('I',r))&&!stop.test(v('F',r)))
      if(v('B',h)==='항목'&&v('H',h)==='단가'&&v('L',h)==='수량'&&v('P',h)==='금액')
        band('품의 금액',h+1,h+15,['H','L','P'],r=>!!v('B',r)&&!stop.test(v('B',r))&&number('H',r))
    }
    if(groups.length)return groups
    for(let h=first;h<=Math.min(first+60,last-1);h++){
      const dates=find(h,/^(?:입사일|퇴사일|근무일자|출근일자|지급일|이체일|입금일)$/)
      const heads=find(h,/^(?:성명|이름|수취인명|사원명|구분|항목|병실)$/)
      if(!dates.length&&!heads.length)continue
      const heads2=find(h,/^(?:소득세|지방소득세|지방세|주민세|환급금액|사업소득금액|사업소득세|차인지급액|총지급액|지급액|급여총액|근무일수|신고금액|실지급액|세액공제후|산정액|금액|일당|입금액|기본급|제수당|출근시간|퇴근시간|지각|조퇴|병가|연차|근무시간|출근|퇴근|시간외수당|단가|수량)$/)
      if(!heads2.length)continue
      const subject=heads.find(c=>/^(?:성명|이름|사원명|수취인명)$/.test(v(c,h)))
      const day=dates.length===1?dates[0]:undefined
      const name=subject||heads[0]
      if(!name&&!day)continue
      const labels=heads2.map(c=>v(c,h))
      let title=''
      if(subject&&labels.some(x=>/소득세|주민세|지방세|신고금액|환급금액/.test(x)))title='소득·세액 내역'
      if(subject&&labels.some(x=>/기본급|급여총액/.test(x)))title='급여 지급·공제'
      if(kind==='transfer'&&labels.some(x=>/입금액|지급액/.test(x)))title='이체 금액'
      if((kind==='attendance'||kind==='careWork')&&labels.some(x=>/조퇴|지각|출근|퇴근/.test(x)))title='근태 내역'
      if((kind==='careWork'||kind==='carePay'||v('A',h)==='호실')&&subject&&labels.some(x=>/일당|근무일수|산정액|세액공제후/.test(x)))title='간병료 산정'
      if(!title)continue
      for(let r=h+1;r<=Math.min(last,h+3000);r++){
        const label=name&&v(name,r)
        if(label&&(stop.test(label)||/^(성명|이름|사원명|수취인명)$/.test(label)))break
        if(name&&!label||day&&!name&&!v(day,r)){if(r<=h+2)continue;break}
        if(heads2.some(c=>{const m=/^SUM\(\$?[A-Z]+\$?(\d+):/i.exec(ws[c+r]?.f||'');return m&&+m[1]<r}))break
        const fields=heads2.filter(c=>numeric(c,r)&&writable(c,r))
        if(fields.length)add(title,r,fields,fields,fields[0],day)
        else for(const c of heads2)if(formula(c,r)){reference(title,c,r);break}
      }
    }
    if(!groups.length)for(const g of refs.values())if(groups.length<48)groups.push(g)
    return groups
  }
  self.PeopleBlocks={detect}
})()
