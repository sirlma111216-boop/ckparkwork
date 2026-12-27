// Read the original workbook, including output sheets. A correction proposal
// never reallocates a charge or changes a monetary input.
;(()=>{
  'use strict'
  const clean=v=>String(v??'').normalize('NFKC').replace(/\s/g,'')
  const val=(s,a)=>s[a]?.v
  const text=(s,a)=>clean(val(s,a))
  const fmt=v=>v.toLocaleString('ko-KR')
  const ref=(c,n,addr)=>{
    if(!c?.f||c.F)return false
    const f=c.f.replaceAll('$',''),bang=f.lastIndexOf('!',f.length-2)
    const tail=f.slice(bang+1)
    return bang>0&&f.slice(0,bang).replace(/^'|'$/g,'').replaceAll("''","'")===n&&
      (tail===addr||tail.startsWith(addr+':')&&/^[A-Z]{1,3}\d+:[A-Z]{1,3}\d+$/.test(tail))
  }
  function words(value){
    if(!Number.isSafeInteger(value)||value<=0||value>=1e12)return ''
    return String(value).split('').reverse().reduce((w,d,i)=>{
      const unit=i%4
      const group=!unit&&Math.floor(value/10**i)%10000?['','만','억'][i/4]:''
      return (+d?((+d===1&&unit?'':'일이삼사오육칠팔구'[d-1])+['','십','백','천'][unit]):'')+group+w
    },'')
  }
  // Retire only an isolated, hidden legacy line, never an active row or a
  // formula used in another calculation. A reference range can span the row.
  function isolated(book,n,row,col){
    for(const s of Object.values(book.Sheets)){
      for(const cell of Object.values(s)){
        if(!cell?.f)continue
        const f=cell.f.replaceAll('$','')
        if(/\b(?:INDIRECT|OFFSET)\s*\(/i.test(f))return false
        if(s!==book.Sheets[n]&&!f.includes(n+'!')&&!f.includes(n.replaceAll("'","''")+"'!"))continue
        if(/\b(?:[A-Z]{1,3}\s*:\s*[A-Z]{1,3}|\d+\s*:\s*\d+)\b/i.test(f))return false
        for(const m of f.matchAll(/(?:^|[^A-Za-z0-9_])([A-Z]{1,3})(\d+)(?::([A-Z]{1,3})(\d+))?/gi)){
          if(col){
            const x=XLSX.utils.decode_col(m[1].toUpperCase()),y=XLSX.utils.decode_col((m[3]||m[1]).toUpperCase())
            if(col<Math.min(x,y)||col>Math.max(x,y))continue
          }
          const a=+m[2],b=+(m[4]||m[2])
          if(Math.min(a,b)<=row&&row<=Math.max(a,b))return false
        }
      }
    }
    return !(book.Workbook?.Names||[]).some(x=>!/^_xlnm\.Print_/.test(x.Name)&&x.Ref?.includes(n))
  }
  function orphanRows(tb,ts,db,ds,plan,notes){
    const t=tb.Sheets[ts],d=db.Sheets[ds]
    for(const [i,n] of tb.SheetNames.entries()){
      const s=tb.Sheets[n]
      if(n===ts||!s||tb.Workbook?.Sheets?.[i]?.Hidden||s['!protect']||!text(s,'A71')||text(s,'A71')!==text(s,'A85'))continue
      const tenant=text(s,'A71')
      if([text(d,'B8'),text(d,'B10')].includes(tenant)||Object.keys(t).some(a=>/^A\d+$/.test(a)&&text(t,a)===tenant))continue
      if(!text(d,'B8')||!text(d,'B10')||text(d,'B8')===text(d,'B10')||text(t,'A81')!=='합계'||text(t,'A113')!=='합계')continue
      for(const [r,first,cols] of [[71,79,'GMS'],[85,111,'GMSY']]){
        if(!s['!rows']?.[r-1]?.hidden||!isolated(tb,n,r))continue
        if([0,1].some(j=>text(s,'A'+(r-1+2*j))!==text(t,'A'+(first+j))||text(t,'A'+(first+j))!==text(d,'B'+(8+2*j))))continue
        const addresses=[...cols].map(c=>c+r)
        if(!addresses.every(a=>{
          const c=s[a],k=a[0]
          return c?.t==='e'&&!c.F&&ref(c,ts,'#REF!')&&ref(s[k+(r-1)],ts,k+first)&&ref(s[k+(r+1)],ts,k+(first+1))
        }))continue
        notes.push(n+' '+r+'행은 현재 두 점포에 없는 숨김 행입니다. 끊어진 참조는 청구 합계에 사용되지 않습니다.')
        for(const addr of addresses)plan.total.push({sheet:n,addr,op:'retire',formula:s[addr].f})
        plan.labels.push(n+' · 숨김 행의 끊어진 참조만 비우기 ('+addresses.join(', ')+')')
      }
    }
  }
  function dates(book,n,addr,proposal,list,labels){
    const original=book.Sheets[n][addr]
    if(!proposal||original?.f||original?.F||typeof original?.v!=='string'||book.Sheets[n]['!protect'])return
    const edits=[{sheet:n,addr,op:'text',before:original.v,raw:proposal}]
    for(const [i,other] of book.SheetNames.entries()){
      if(other===n)continue
      const ws=book.Sheets[other]
      for(const a of Object.keys(ws)){
        const c=ws[a]
        if(!ref(c,n,addr))continue
        if(ws['!protect']||book.Workbook?.Sheets?.[i]?.Hidden||c.t!=='s'||c.v!==original.v||!/^A(?:3|46)$/.test(a))return
        edits.push({sheet:other,addr:a,op:'cache',formula:c.f,raw:proposal})
      }
    }
    list.push(...edits)
    labels.push(n+' '+addr+' · '+proposal+(edits.length>1?' (연결된 출력 시트 포함)':''))
  }
  function printed(db,ds,d,plan,issues){
    for(const [i,n] of db.SheetNames.entries()){
      if(n===ds||db.Workbook?.Sheets?.[i]?.Hidden)continue
      const s=db.Sheets[n]
      if(!s||s['!protect']||!ref(s.A3,ds,'A3'))continue
      for(const [r,total,caption] of [[8,'W10','A12'],[10,'AA12','A14']]){
        const target='AA'+r,amount=d(target),v=val(s,total),cell=s[caption],raw=cell?.v
        const line=r===8?'W8':'AA10'
        if(!ref(s[line],ds,target)||text(s,'B'+r)!==text(db.Sheets[ds],'B'+r))continue
        if(!Number.isSafeInteger(amount)||amount<=0||amount!==v||amount!==val(s,line)||amount!==val(db.Sheets[ds],target)){
          issues.push(n+' '+total+' · 출력용 총납부금액과 점포별 '+target+'의 금액을 확인하세요.');continue
        }
        const m=typeof raw==='string'&&raw.match(/^(.*청구금액\s*[:：]\s*일금\s*)([가-힣\s]+?)(원정\s*\(\s*[\\₩￦]?\s*)([\d,]+)(\s*원?\s*\)\s*)$/)
        if(!m||cell.f||cell.F||!words(amount))continue
        if(+m[4].replaceAll(',','')===amount&&clean(m[2]).replace(/일([십백천])/g,'$1')===words(amount))continue
        const next=m[1]+words(amount)+m[3]+fmt(amount)+m[5]
        issues.push(n+' '+caption+' · 청구 문구의 한글 또는 숫자가 '+total+'의 '+fmt(amount)+'원과 다릅니다. 인쇄 전 확인하세요.')
        plan.detail.push({sheet:n,addr:caption,op:'text',before:raw,raw:next})
        plan.labels.push(n+' '+caption+' · 청구 문구를 현재 '+total+'의 '+fmt(amount)+'원과 일치시키기 (한글 및 숫자)')
      }
      if(s.E12?.f==='F39'&&!s.E12.F&&text(s,'A12')==='소계'&&/수도사용량/.test(text(s,'E5'))&&
         ref(s.E10,ds,'E10')&&text(s,'B10')===text(db.Sheets[ds],'B10')&&
         ['E8','E9','E11'].every(a=>!s[a]?.f&&!text(s,a))&&Number.isFinite(d('E10'))&&d('E10')===s.E10.v&&
         Number.isFinite(val(s,'E12'))&&val(s,'E12')!==d('E10')&&isolated(db,n,12,4)){
        issues.push(n+' E12 · 출력용 수도 사용량 소계가 '+fmt(s.E12.v)+'㎥입니다. 해당 점포의 E10은 '+fmt(s.E10.v)+'㎥입니다.')
        plan.detail.push({sheet:n,addr:'E12',op:'quantity',formula:'F39',raw:d('E10')})
        plan.labels.push(n+' E12 · 수도 사용량 소계를 점포별 실제 사용량 '+fmt(d('E10'))+'㎥로 연결')
      }
    }
  }
  // These are printed explanations, not monetary inputs. Require the two
  // sources to agree independently before replacing any literal calculation.
  function captions(ctx,plan){
    const {tb,db,ts,ds,t,d,output}=ctx
    const a=tb.Sheets[ts],b=db.Sheets[ds]
    const fixed=n=>n.toLocaleString('ko-KR',{minimumFractionDigits:2,maximumFractionDigits:2})
    function update(addr,format,raw,label,row,col){
      const c=b[addr]
      if(c?.f||c?.F||typeof c?.v!=='string'||!format.test(c.v)||clean(c.v)===clean(raw))return
      output.issues.push('점포별 '+addr+' · '+label+' 설명이 현재 자료와 다릅니다. 계산에 사용하는 숫자는 별도입니다.')
      if(!isolated(db,ds,row,col))return
      plan.detail.push({sheet:ds,addr,op:'text',before:c.v,raw})
      plan.labels.push(ds+' '+addr+' · '+label+' 설명을 '+raw+'로 교정')
    }
    const area=t('I35'),cost=t('S5'),rate=d('D17')
    if(cost>0&&Number.isSafeInteger(cost)&&area>0&&area===d('I17')&&area===d('C12')&&
      /일반관리비/.test(text(a,'D5'))&&/평당단가/.test(text(b,'B17'))&&cost===t('K31')&&
      Number.isFinite(rate)&&Number((cost/area).toFixed(2))===rate&&rate===b.D17?.v)
      update('E17',/^\(\s*[\d,]+\s*\/\s*[\d,.]+\s*\)$/,'('+fmt(cost)+'/'+fixed(area)+')','일반관리비 단가',17,4)
    const units=t('G68'),bill=t('L68')
    if(Number.isSafeInteger(units)&&units>0&&units===d('F37')&&units===b.F37?.v&&
      Number.isSafeInteger(bill)&&bill>0&&bill===d('G37')&&bill===b.G37?.v&&bill===d('T12')&&
      /총사용량/.test(text(a,'A68'))&&/총사용량/.test(text(b,'B37'))&&Math.abs(t('AB68')-bill/units)<1e-6){
      const unit=Number((bill/units).toFixed(2))
      update('I37',/^\(\s*[\d,]+원?\s*\/\s*[\d,]+㎥\s*=\s*[\d,.]+원\s*\)$/,'('+fmt(bill)+'/'+fmt(units)+'㎥='+fixed(unit)+'원)','수도 고지 단가',37,8)
      if(Number.isFinite(d('Q37'))&&d('Q37')!==unit){
        output.auditNotes.push('수도 고지 단가 '+fixed(unit)+'원과 점포 배분 단가 Q37 '+fixed(d('Q37'))+'원이 다릅니다. 수도 합계는 일치해 배분식과 수기 단가를 유지합니다.')
      }
    }
  }
  function inspect(ctx){
    const {tb,db,ts,ds,t,d,tp,dp,headOK,titleOK,feeTotal,feeDetail,output}=ctx
    const {issues,auditNotes:notes}=output
    const plan={labels:[],total:[],detail:[]}
    const a=tb.Sheets[ts],b=db.Sheets[ds]
    if(t('S20')>0&&a.G119?.f&&t('G119')!==t('S20')&&/점검/.test(text(a,'D20'))&&
      /점검/.test(text(a,'B115'))&&t('S20')===d('P12')){
      issues.push('점검비 S20과 점포별 P12는 '+fmt(t('S20'))+'원으로 일치합니다. 별도 내역 G119와 B115의 점검일은 증빙으로 확인하세요.')
    }
    if(t('S5')!==d('F12')&&/일반관리비/.test(text(a,'D5'))&&b.F8?.f&&!b.F10?.f&&Number.isSafeInteger(d('F10'))){
      notes.push('일반관리비 · F8은 단가로 계산하고 F10은 직접 입력합니다. 총괄표 S5와 두 점포 합계를 확인하세요.')
      const extra=a.K30?.f?.match(/^\d+\+(\d+)$/),fixed=b.F8.f.match(/^ROUNDUP\(C8\*D17,-1\)\+(\d+)$/)
      if(extra&&fixed&&+extra[1]!==+fixed[1]&&text(a,'B30')==='재경비'){
        notes.push('총괄표 재경비 K30에는 '+fmt(+extra[1])+'원이 더해지고 점포별 F8에는 '+fmt(+fixed[1])+'원이 더해집니다. 두 가산액의 적용 기준을 확인하세요.')
      }
    }
    if(t('S12')!==d('X12')&&/TV수신료/i.test(text(a,'F12'))&&b.X12?.f==='X10')
      notes.push('TV 수신료 · 고지서 표기액을 총괄표 L59와 명세서 X10에 대조하세요.')
    if(!headOK||!titleOK||![tp,dp].every(p=>p&&!p.partial&&(p.valid||p.suggestion))||
      !Number.isSafeInteger(feeTotal)||!Number.isSafeInteger(feeDetail)||feeTotal!==a.S23?.v||feeDetail!==b.Z12?.v||
      a['!protect']||b['!protect']||a.A3?.f||b.A3?.f||a.A52?.f)return
    dates(tb,ts,'A52',tp.suggestion,plan.total,plan.labels)
    dates(db,ds,'A3',dp.suggestion,plan.detail,plan.labels)
    orphanRows(tb,ts,db,ds,plan,notes)
    captions(ctx,plan)
    printed(db,ds,d,plan,issues)
    output.repairPlan=plan
  }
  function verify(before,after,edits){
    if(JSON.stringify(before.SheetNames)!==JSON.stringify(after.SheetNames))return false
    let count=0
    for(const n of before.SheetNames){
      const a=before.Sheets[n],b=after.Sheets[n]
      if(!b||JSON.stringify(a['!merges'])!==JSON.stringify(b['!merges'])||
         JSON.stringify(a['!rows'])!==JSON.stringify(b['!rows']))return false
      for(const addr of new Set([...Object.keys(a),...Object.keys(b)])){
        if(addr.startsWith('!'))continue
        const c=a[addr],d=b[addr],e=edits.find(t=>t.sheet===n&&t.addr===addr)
        if(!e){
          if(c?.v!==d?.v||c?.f!==d?.f||c?.F!==d?.F||c?.t!==d?.t||c?.z!==d?.z)return false
        }else{
          count++
          if(e.op==='retire'){
            if(d?.f||d?.v!=null||d?.t==='e')return false
          }else if(d?.v!==e.raw||d?.f!==(e.op==='quantity'?'E10':c?.f)||d?.z!==c?.z)return false
        }
      }
    }
    return count===edits.length
  }
  self.FeeAudit={inspect,verify,words}
})()
