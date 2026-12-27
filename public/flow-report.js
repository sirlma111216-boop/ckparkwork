// Reconcile a single ledger date with a single report date. Each owned cell is
// checked against its last written value before any mutation is proposed.
;(()=>{
  'use strict'
  const kinds={
    bank:['병원비 계좌수입',/^(?:병원비계좌수입|계좌병원비(?:수입)?|병원비계좌입금)$/],
    cash:['병원비 현금수입',/^(?:병원비현금수입|현금병원비(?:수입)?|병원비현금입금)$/],
    card:['카드수입',/^카드수입$/],
    care:['간병비',/^간병(?:비|료)(?:수입)?$/],
    other:['기타수입',/^기타(?:수입)?$/]
  }
  // A label such as 의료급여 is not equivalent to 의료급여 채권외.
  // Use only exact counterparts printed in both books.
  const otherKinds={
    'other-industrial':['산재진료비',/^산재진료비$/],
    'other-medical':['의료급여 채권외',/^의료급여채권외$/],
    'other-health':['국민건강 채권외',/^국민건강채권외$/],
    'other-disability':['장애인 채권외',/^장애인채권외$/],
    'other-nursing':['장기요양 채권',/^장기요양채권$/],
    'other-outpatient':['산재외래',/^산재외래$/],
    'other-insurance':['건강보험',/^건강보험$/],
    'other-assistance':['의료급여',/^의료급여$/]
  }
  const clean=v=>String(v??'').normalize('NFKC').replace(/\s+/g,'')
  const empty=v=>v==null||v===''
  const same=(a,b)=>a===b||empty(a)&&empty(b)
  const validAmount=n=>Number.isFinite(n)&&Math.abs(n)<=Number.MAX_SAFE_INTEGER
  const matchAmount=(v,n)=>v===n||typeof v==='string'&&/^[+-]?\d[\d,]*(?:\.\d+)?$/.test(v.trim())&&Number(v.replaceAll(',',''))===n
  const keyOf=d=>d.replaceAll('-','.')
  function dayNumber(book,day){
    return Math.floor(Date.parse(day)/86400000)+25569-(book.Workbook?.WBProps?.date1904?1462:0)
  }
  function sameDate(v,day,n){
    if(/^\d{5,7}(?:\.\d+)?$/.test(clean(v)))return Math.floor(Number(v))===n
    const parts=clean(v).match(/^(\d{4})[년./-]?(\d\d?)[월./-]?(\d\d?)(?:일|$|T|\.)/)
    return !!parts&&parts.slice(1).map(t=>t.padStart(2,'0')).join('.')===keyOf(day)
  }
  function locked(ws,a,allowConstant){
    const c=ws[a],p={c:a.charCodeAt(0)-65,r:Number(a.slice(1))-1}
    return !!(ws['!protect']||c?.F||c?.t==='e'||(c?.f&&!(allowConstant&&/^[\d()+\-*/., ]+$/.test(c.f)))||
      ws['!merges']?.some(({s,e})=>p.c>=s.c&&p.c<=e.c&&p.r>=s.r&&p.r<=e.r&&(p.r!==s.r||p.c!==s.c)))
  }
  function describe(x){
    const words=[x.category,x.payee,x.memo,x.note].map(v=>String(v??'').trim())
    const label=words[0]||words[2]||words[1]||'지출'
    const seen=new Set([clean(label)])
    const notes=words.slice(1).filter(v=>{
      const n=clean(v)
      if(!n||seen.has(n))return false
      seen.add(n)
      return true
    })
    return {id:x.id,C:label,D:x.amount,E:notes.join(' · ')}
  }
  function plan({wb,day,source,previous,edits=[],sourceDay}){
    const issues=[],notes=[],old=previous?.records||{}
    let sheet='',matched=0
    const stop=message=>({valid:false,sheet,edits:[],records:{...old},issues:[...issues,message],notes,matched:0})
    if(!/^\d{4}-\d\d-\d\d$/.test(day)||!Number.isFinite(Date.parse(day))||new Date(day).toISOString().slice(0,10)!==day||
      sourceDay&&sourceDay!==day||source?.day&&source.day!==day)return stop('경리일보와 보고서의 작성일을 확인하세요.')
    if(!source||!wb?.SheetNames?.length||!self.FormDrivers?.report)return stop('보고서와 경리일보 자료를 확인하세요.')
    const serial=dayNumber(wb,day),prefix=day+':',incPrefix=prefix+'income:',expPrefix=prefix+'expense:'
    const exact=wb.SheetNames.filter(n=>sameDate(wb.Sheets[n]?.E5?.v,day,serial)&&/일일보고/.test(clean(wb.Sheets[n]?.B2?.v)))
    if(exact.length>1)return stop('작성일이 같은 일일보고서가 여러 장입니다. 대상 시트를 확인하세요.')
    const writes=new Map(),manual=new Map(),cleared=new Set()
    function value(n,a){
      if(n===sheet){
        if(writes.has(a))return writes.get(a)
        if(manual.has(a))return manual.get(a)
        if(cleared.has(a))return ''
      }
      return wb.Sheets[n]?.[a]?.v
    }
    // Reuse exactly the same structural validation, clone policy and subtotal
    // calculation as the standalone daily-report form.
    function model(){
      const ctx={wb,day,ym:day.slice(0,7),sheet,kind:'report',code:'report',g:2,sources:{},value,
        edits:[...manual.keys(),...writes.keys()].map(addr=>({sheet,addr,raw:value(sheet,addr)})),
        cell:(n,addr,type,suggest,reason,constant=false)=>({sheet:n,addr,type,suggest,reason,
          locked:locked(wb.Sheets[n],addr,constant),value:value(n,addr)})}
      return self.FormDrivers.report(ctx)
    }
    const initial=model()
    sheet=initial.sheet
    const ws=wb.Sheets[sheet],target=initial.copyTo||sheet
    const rows=title=>initial.sections.find(s=>s.title===title)?.rows.map(row=>row[0])||[]
    const incomes=rows('수입 보고'),costs=rows('지출 보고')
    if(!ws||!incomes.length||!costs.length||incomes.at(-1)>=costs[0])return stop(initial.issues.at(-1)||'일일보고의 수입·지출 합계 범위를 확인하세요.')
    if(ws['!protect']||wb.Workbook?.Sheets?.[wb.SheetNames.indexOf(sheet)]?.Hidden)return stop('보호되거나 숨긴 일일보고 시트에는 자동 반영할 수 없습니다.')
    if(!initial.copyTo&&exact[0]!==sheet)return stop('선택한 보고서의 날짜를 확인하세요.')
    if(initial.copyTo&&locked(ws,'E5',false))return stop('보고서 작성일 칸이 잠겨 있습니다.')
    if(initial.copyTo&&edits.length)return stop('기존 보고서 입력을 먼저 저장한 후 새 날짜를 연결하세요.')
    for(const item of edits){
      if(item.sheet&&item.sheet!==sheet)continue
      if(item.addr==='E5'&&!sameDate(item.raw,day,serial))return stop('보고서 작성일이 변경되어 자동 반영을 보류했습니다.')
      manual.set(item.addr,item.raw)
    }
    for(const a of initial.clearOnCopy||[])cleared.add(a)
    const at=a=>value(sheet,a)
    const fixed=a=>manual.has(a)||locked(ws,a,cleared.has(a))
    const set=(a,v)=>{if(!same(at(a),v))writes.set(a,v)}
    const records={...old}
    const held=new Set(source.holdTypes||[])
    const income={...source.income},labels={...kinds}
    // A report with a separate care row must never receive an inclusive
    // bank amount as well. Only the daily choice for a single row may combine.
    const careRows=incomes.filter(r=>kinds.care[1].test(clean(at('C'+r))))
    const separateCare=careRows.length>0
    if(careRows.length===1&&source.splitCare)held.delete('bank')
    if(source.careRule&&source.reportAmounts&&(Object.hasOwn(income,'bank')||Object.hasOwn(income,'care'))){
      if(source.mixedCare)held.delete('bank')
      if(!separateCare){
        const {bank,care}=source.reportAmounts
        income.bank=source.careRule==='combined'&&care!=null?(bank??0)+care:bank
        delete income.care
      }
    }
    const splitBefore=Object.keys(otherKinds).some(k=>old[incPrefix+k])
    if(!held.has('other')&&Object.hasOwn(income,'other')&&(splitBefore||
      Array.isArray(source.receipts)&&!old[incPrefix+'other']&&!incomes.some(r=>kinds.other[1].test(clean(at('C'+r)))))){
      const sums=new Map()
      let total=0,unknown=false
      for(const entry of source.receipts||[]){
        if(!['other','unknown'].includes(entry?.type)||entry.amount==null)continue
        const k=Object.keys(otherKinds).find(k=>otherKinds[k][1].test(clean(entry.category)))
        if(!k||!validAmount(entry.amount)){unknown=true;continue}
        sums.set(k,(sums.get(k)||0)+entry.amount)
        total+=entry.amount
        if(incomes.filter(r=>otherKinds[k][1].test(clean(at('C'+r)))).length!==1)unknown=true
      }
      if(unknown||(income.other===null?sums.size>0:!sums.size||total!==income.other)){
        issues.push('기타수입의 항목명 또는 합계가 일치하지 않습니다. 관련 수입은 기존 값을 유지합니다.')
      }else for(const [k,spec] of Object.entries(otherKinds)){
        if(!sums.has(k)&&!old[incPrefix+k])continue
        labels[k]=spec
        income[k]=sums.get(k)??null
      }
      delete income.other
    }
    const received=Object.entries(labels).filter(([k,[name]])=>{
      if(held.has(k)||!Object.hasOwn(income,k))return false
      if(income[k]===null||validAmount(income[k]))return true
      issues.push(name+' 금액을 확인할 수 없어 이전 입력을 유지합니다.')
      return false
    })
    let expenses=!source.holdExpenses&&Array.isArray(source.expenses)
    const lines=new Map(),ids=new Set()
    if(expenses)for(const entry of source.expenses){
      const id=entry?.id
      if(typeof id!=='string'||!/^[a-zA-Z0-9._-]{1,120}$/.test(id)||ids.has(id)||entry.amount!==null&&!validAmount(entry.amount)){
        expenses=false
        issues.push('지출 행 번호 중복 또는 금액 오류가 있어 지출 전체를 유지합니다.')
        break
      }
      ids.add(id)
      if(entry.amount===null)continue
      const line=describe(entry)
      if(![entry.category,entry.memo,entry.payee].some(v=>clean(v))||line.C.length>32767||line.E.length>32767){
        expenses=false
        issues.push('지출 과목·거래처·내용이 없거나 길이가 초과되어 지출 전체를 유지합니다.')
        break
      }
      lines.set(id,line)
    }
    if(source.holdExpenses)notes.push('경리일보의 지출 명세를 확인하기 전까지 지출은 변경하지 않습니다.')
    if(held.size)notes.push('미확인 수입 항목은 기존 값을 유지합니다.')
    const oldRows=new Map(),claimed=new Set()
    const rowValues=(r,line)=>({['C'+r]:line.C,['D'+r]:line.D,['E'+r]:line.E})
    const validHistory=(key,o)=>{
      if(o?.sheet!==target||initial.copyTo||!o.values||typeof o.values!=='object')return false
      const addresses=Object.keys(o.values),a=addresses[0]
      if(!/^[CDE]\d+$/.test(a))return false
      const row=+a.slice(1)
      if(key.startsWith(expPrefix)){
        if(!costs.includes(row)||addresses.length!==3||!['C','D','E'].every(c=>Object.hasOwn(o.values,c+row)))return false
        oldRows.set(key.slice(expPrefix.length),row)
      }else{
        const k=key.slice(incPrefix.length)
        if(!incomes.includes(row)||addresses.length!==1||a!=='D'+row||!labels[k]?.[1].test(clean(at('C'+row))))return false
      }
      for(const addr of addresses){
        if(claimed.has(addr)||fixed(addr)||!same(at(addr),o.values[addr]))return false
        claimed.add(addr)
      }
      return true
    }
    for(const [key,o] of Object.entries(old)){
      if(!key.startsWith(prefix))continue
      if(!key.startsWith(expPrefix)&&!key.startsWith(incPrefix))continue
      if(key.startsWith(expPrefix)&&!expenses||key.startsWith(incPrefix)&&!received.some(([k])=>key===incPrefix+k))continue
      if(!validHistory(key,o))return stop('보고서의 이전 자동 입력이 수정되었거나 행 위치가 바뀌었습니다. 수기 내용을 보존하고 자동 반영을 중단했습니다.')
    }
    for(const [k,[name,re]] of received){
      const key=incPrefix+k,amount=income[k],existing=old[key]
      if(amount===null&&!existing)continue
      const matches=incomes.filter(r=>re.test(clean(at('C'+r))))
      if(matches.length!==1){
        if(amount||existing)issues.push(name+(matches.length?' 입력 칸이 여러 곳입니다.':' 전용 칸이 없어 반영하지 않았습니다.'))
        continue
      }
      const a='D'+matches[0]
      if(fixed(a)){issues.push(name+' '+a+'은 수식·보호 또는 직접 입력 칸으로 유지합니다.');continue}
      if(!existing&&!empty(at(a))){
        if(matchAmount(at(a),amount))matched++
        else issues.push(name+' '+a+'에 다른 금액이 있어 기존 값을 유지합니다.')
        continue
      }
      set(a,amount??'')
      if(amount===null)delete records[key]
      else records[key]={sheet:target,values:{[a]:amount}}
      matched++
    }
    if(expenses){
      const fields=r=>['C'+r,'D'+r,'E'+r]
      const reserved=new Set(oldRows.values())
      const manualRows=costs.filter(r=>!reserved.has(r)&&!empty(at('D'+r)))
      const used=new Set()
      const duplicate=(row,line)=>{
        const c=clean(at('C'+row)),e=clean(at('E'+row))
        return matchAmount(at('D'+row),line.D)&&((c&&c===clean(line.C))||(e&&e===clean(line.E)))
      }
      const writeLine=(row,id,line)=>{
        const key=expPrefix+id,values=rowValues(row,line)
        for(const [addr,v] of Object.entries(values))set(addr,v)
        records[key]={sheet:target,values}
        reserved.add(row)
        matched++
      }
      for(const [id,row] of oldRows){
        if(lines.has(id))continue
        for(const a of fields(row))set(a,'')
        delete records[expPrefix+id]
        reserved.delete(row)
        matched++
      }
      const pending=[]
      for(const [id,line] of lines){
        const existing=oldRows.get(id)
        if(existing){
          if(manualRows.some(r=>duplicate(r,line))){
            issues.push('지출 '+id+'과 같은 수기 행이 있어 기존 자동 입력을 유지합니다.')
            continue
          }
          writeLine(existing,id,line)
          continue
        }
        const manualRow=manualRows.find(r=>!used.has(r)&&duplicate(r,line))
        if(manualRow){used.add(manualRow);matched++;continue}
        if(manualRows.some(r=>duplicate(r,line))){
          issues.push('지출 '+id+'과 같은 수기 내역이 여러 지출에 해당해 추가하지 않았습니다.')
          continue
        }
        pending.push(line)
      }
      const unsettled=manualRows.filter(r=>!used.has(r))
      const manualTotal=unsettled.reduce((n,r)=>n+Number(at('D'+r)),0)
      const combined=unsettled.length&&pending.length>1&&manualTotal===pending.reduce((n,line)=>n+line.D,0)
      if(combined)issues.push('기존 수기 지출 합계와 경리일보의 남은 지출 합계가 같아 추가하지 않았습니다. 합산 내역을 확인하세요.')
      else for(const line of pending){
        if(unsettled.some(r=>matchAmount(at('D'+r),line.D)||clean(at('C'+r))===clean(line.C))){
          issues.push('지출 '+line.id+'과 같은 금액 또는 과목의 수기 내역을 확인하세요. 중복을 피하려고 추가하지 않았습니다.')
          continue
        }
        const row=costs.find(r=>!reserved.has(r)&&fields(r).every(a=>!fixed(a)&&empty(at(a))))
        if(!row){issues.push('지출 '+line.id+'을 적을 빈 행이 없습니다.');continue}
        writeLine(row,line.id,line)
      }
    }
    if(!writes.size)return {valid:true,sheet,edits:[],records,issues,notes,matched}
    if(initial.copyTo){
      set('E5',serial)
      notes.push('기존 일일보고 양식을 복제해 '+target+' 시트에 반영합니다. 이전 날짜의 거래와 인사 입력은 초기화합니다.')
      if(initial.issues.some(msg=>msg.includes('숫자 수식')))notes.push('직전 거래의 숫자 수식은 새 시트에서 비웁니다.')
    }
    const calc=model()
    if(calc.copyTo!==initial.copyTo||calc.sheet!==sheet)return stop('반영 중 보고서의 시트가 변경되어 중단했습니다.')
    const output=[...writes].filter(([addr,raw])=>initial.copyTo||!same(ws[addr]?.v,raw)).map(([addr,raw])=>({sheet,addr,raw}))
    return {valid:true,sheet,copyTo:initial.copyTo,clearOnCopy:initial.clearOnCopy,formulaCache:calc.formulaCache,rowGroups:calc.rowGroups,
      edits:output,records,issues,notes,matched,separateCare}
  }
  self.FlowReport={plan}
})()
