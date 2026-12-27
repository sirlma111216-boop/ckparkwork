// Read only the worksheets explicitly selected for this draft. The output
// describes inputs and suggested values, never a replacement worksheet.
;(() => {
  const clean = v => String(v??'').replace(/\s+/g,'')
  const text = (s,a) => clean(s?.[a]?.v)
  const label = (s,a) => String(s?.[a]?.v??'').trim()
  const filled = v => v!==undefined && v!==null && String(v).trim()!==''
  const numeric = v => /^[-+]?\d+(\.\d+)?$/.test(clean(v).replace(/[,원]/g,''))
  const number = v => numeric(v) ? Number(clean(v).replace(/[,원]/g,'')) : 0
  const range = (first,last) => Array.from({length:Math.max(0,last-first+1)},(_,i)=>first+i)
  const sum = (a,fn) => a.reduce((n,r)=>n+fn(r),0)
  // A hidden template line can still contain yesterday's payer, a date, or
  // even an old settlement. Repetition across tabs is not proof of a label.
  // Keep only generic item names, never arbitrary text surrounding them.
  const paymentType=/병원비현금수입|간병비현금수입|양방현금수입|한방현금수입|외래정산|중간정산|중도금|퇴원정산|간병비/
  const fixedIncome=new Set((
    '병원비계좌수입 계좌병원비 계좌병원비수입 병원비계좌입금 병원비현금수입 현금병원비 현금병원비수입 병원비현금입금 '+
    '카드수입 카드입금 카드매출 간병비 간병료 간병비수입 간병료수입 기타 기타수입 예금이자 결산이자 퇴직연금 '+
    '산재진료비 의료급여채권외 국민건강채권외 장애인채권외 장기요양채권 산재외래 건강보험 의료급여 '+
    '보호건생비 장애인수입 보훈 보건소 지역보건 건생비채권 장기의료채권 채용지원금 국고보조금 근로복지공단 국민연금공단'
  ).split(' '))
  const fixedDetails=new Set((
    '국민건강초심 국민건강재심 의료급여초심 의료급여재심 의료급여건생비 장애인채권 산재보험수입 산재진료비 자동차보험 '+
    '백신접종비 건강검진비 손실보상금 퇴직연금환급금 장애인고용지원금 여성인턴제지원금 단축근로지원금 일자리지원금 '+
    '채용지원금 방역지원사업보조금 육아휴직대체인력지원금 근로시간단축지원금 고용촉진장려금 고용장려금'
  ).split(' '))
  const ymd = d => d.toISOString().slice(0,10)
  function dateOf(v,book) {
    const x = clean(v)
    if (/^\d{5,7}(\.\d+)?$/.test(x)) {
      const n = Math.floor(+x)+(book?.Workbook?.WBProps?.date1904?1462:0)
      return ymd(new Date((n-25569)*86400000))
    }
    const m = /^([1-9]\d{3})[년./-]?(\d\d?)[월./-]?(\d\d?)(?:일|$|T|\.)/.exec(x)
    if(!m)return ''
    const d = new Date(Date.UTC(+m[1],+m[2]-1,+m[3]))
    return +m[2]===d.getUTCMonth()+1&&+m[3]===d.getUTCDate()?ymd(d):''
  }
  const lastRow = s => Math.min(50000,Number(s?.['!ref']?.match(/(\d+)$/)?.[1])||0)
  function rowOf(s,col,re,start=1,end=350) {
    for(let i=start;i<=end;i++)if(re.test(text(s,col+i)))return i
    return 0
  }
  // Do not assume a fixed row count. The subtotal ranges, headings and
  // the number of lines for leave / payments vary from one day to the next.
  function totals(s,c) {
    const a=[]
    for(let i=1;i<=350;i++){
      const f=clean(s[c+i]?.f).replace(/\$/g,'').toUpperCase()
      const m=new RegExp('^SUM\\('+c+'(\\d+):[A-Z]+(\\d+)\\)$').exec(f)
      if(m && +m[1]<=+m[2] && +m[2]<i)a.push({first:+m[1],last:+m[2],total:i})
    }
    return a
  }
  function dated(book,addr) {
    return book.SheetNames.map(sheet=>({sheet,s:book.Sheets[sheet],date:dateOf(book.Sheets[sheet]?.[addr]?.v,book)}))
      .filter(r=>r.date).sort((a,b)=>b.date.localeCompare(a.date))
  }
  // Only the local SUM(rectangle) and additive references used in these forms
  // are recomputed. Do not evaluate arbitrary workbook formulas or reuse cached
  // values of unsupported expressions as dependencies of a new total.
  function dailyCache(s,value,cleared){
    const results={},memo=new Map(),active=new Set()
    const coord=/^([A-Z]{1,2})([1-9]\d{0,2})$/
    const col=v=>[...v].reduce((n,c)=>n*26+c.charCodeAt(0)-64,0)
    const letter=n=>n>26?String.fromCharCode(64+Math.floor((n-1)/26))+String.fromCharCode(65+(n-1)%26):String.fromCharCode(64+n)
    const normalized=f=>String(f??'').replace(/\$/g,'').trim().toUpperCase()
    function get(a,depth=0,range=false){
      if(depth>32||active.has(a))return null
      const cell=s[a]
      if(!cell?.f||cleared.has(a)){
        const v=value(a)
        if(cell?.t==='e')return null
        if(v===undefined||v===null||v==='')return 0
        if(Number.isFinite(v))return v
        if(range)return 0 // Excel SUM ignores text and booleans in a range.
        return typeof v==='string'&&/^[+-]?\d+(\.\d+)?$/.test(v.trim())?Number(v):null
      }
      if(memo.has(a))return memo.get(a)
      if(cell.F)return null
      const f=normalized(cell.f)
      if(!f||f.length>512)return null
      active.add(a)
      let n=null
      const rect=f.match(/^SUM\(([A-Z]{1,2})([1-9]\d{0,2}):([A-Z]{1,2})([1-9]\d{0,2})\)$/)
      if(rect){
        const x=col(rect[1]),y=col(rect[3]),top=+rect[2],bottom=+rect[4]
        if(x<=y&&top<=bottom&&y<=52&&bottom<=350&&(bottom-top+1)*(y-x+1)<=3000){
          n=0
          for(let i=top;i<=bottom&&n!=null;i++)for(let j=x;j<=y;j++){
            const v=get(letter(j)+i,depth+1,true)
            if(v==null){n=null;break}
            n+=v
          }
        }
      }else if(/^[+-]?(?:[A-Z]{1,2}[1-9]\d{0,2}|\d+(?:\.\d+)?)(?:[-+](?:[A-Z]{1,2}[1-9]\d{0,2}|\d+(?:\.\d+)?))*$/.test(f)){
        n=0
        for(const [,sign,term] of f.matchAll(/([+-]?)([A-Z]{1,2}[1-9]\d{0,2}|\d+(?:\.\d+)?)/g)){
          const v=coord.test(term)?get(term,depth+1):Number(term)
          if(v==null){n=null;break}
          n+=sign==='-'?-v:v
        }
      }
      active.delete(a)
      if(!Number.isFinite(n))n=null
      memo.set(a,n)
      return n
    }
    for(const a of Object.keys(s)){
      if(!s[a]?.f||cleared.has(a))continue
      const p=a.match(coord)
      if(!p||col(p[1])>52||+p[2]>350)continue
      const value=get(a)
      if(value!=null&&/[A-Z]/i.test(s[a].f))results[a]=value
    }
    return results
  }
  function incomes(ctx,out){
    const data={}
    for(const kind of ['receipt','bank','cash']){
      const books=ctx.sources[kind]||[]
      if(books.length>1)out.issues.push('같은 종류의 장부가 여러 개입니다. 중복을 막기 위해 채널별로 해당일 내역이 있는 첫 자료를 사용합니다.')
      for(const b of books){
        for(const [ch,rows] of Object.entries(ExcelMatch.extract(b,kind))){
          const items=rows.filter(r=>r.date===ctx.day)
          if(!items.length)continue
          const good=items.filter(r=>!r.invalid&&r.values.slice(r.values.length===11?4:r.values.length===5?1:2)
            .every(x=>!x||x==='-'||numeric(x)))
          if(items.length!==good.length)out.issues.push('수식 오류나 금액 형식이 불확실한 입금 '+(items.length-good.length)+'행을 합산에서 제외했습니다.')
          if(!good.length)continue
          const sums=good[0].values.map((_,i)=>sum(good,r=>number(r.values[i])))
          const full=sums.length===11
          const total=ch==='cash'?sums[3]+sums[4]:sums.at(-1)
          const dataRow={kind,full,total,care:ch==='cash'?sums[4]:full?sums[9]:0,medical:ch==='cash'?sums[3]:full?sums[8]:total,sums}
          if(full&&(total!==sums[8]+sums[9]||sums[8]!==sum([4,5,6,7],i=>sums[i])))
            out.issues.push('계좌 정산 항목의 합과 총계가 다릅니다. 입금 대조를 먼저 확인하세요.')
          if(data[ch]&&data[ch].total!==total)
            out.issues.push((ch==='cash'?'현금':'계좌')+' 장부 간 '+ctx.day+' 합계가 다릅니다. 전표를 확인하세요.')
          if(!data[ch]||kind==='cash'&&data[ch].kind!=='cash')data[ch]=dataRow
        }
      }
    }
    if(data.general&&(data.hana||data.kb)){
      delete data.general
      out.issues.push('은행을 알 수 없는 입금은 중복을 막기 위해 은행별 합계에서 제외했습니다.')
    }
    if(data.general||Object.values(data).some(x=>x.kind!=='cash'&&!x.full&&x!==data.cash))
      out.issues.push('단순 입금표는 병원비와 간병비 구분이 없습니다. 병원비로 분류해도 되는지 확인하세요.')
    out.notes.push('기준일 '+ctx.day+' 하루 자료입니다. 계좌는 병원비입금내역, 현금은 현금수입을 우선하며 같은 거래를 두 번 더하지 않습니다.')
    if(!data.hana&&!data.kb&&!data.general)out.issues.push('해당일 계좌 입금 기록을 찾지 못했습니다. 원장과 선택일을 확인하세요.')
    if(!data.cash)out.issues.push('해당일 현금 기록을 찾지 못했습니다. 현금 시재를 확인하세요.')
    return data
  }

  function driver(ctx,report){
    const {wb,day,sources}=ctx, ym=day.slice(0,7), md=day.slice(5).replace('-','.')
    const monthly=!report&&wb.SheetNames.some(n=>/^\d{4}[.-]\d\d?$/.test(n)&&/잔액/.test(text(wb.Sheets[n],'G6')))
    const addr=report?'E5':'D3'
    const layout=s=>report?/일일보고/.test(text(s,'B2')):/수입/.test(text(s,monthly?'K6':'E4'))
    const found=monthly?wb.SheetNames.map(sheet=>({sheet,date:sheet.replace('.','-').replace(/-(\d)$/,'-0$1'),s:wb.Sheets[sheet]}))
      .filter(o=>/^\d{4}-\d\d$/.test(o.date)&&layout(o.s)).sort((a,b)=>b.date.localeCompare(a.date)):dated(wb,addr).filter(o=>layout(o.s))
    const key=monthly?ym:day
    const exact=found.find(r=>r.date===key),prev=found.find(r=>r.date<key)
    // A reused December file can contain last January's 01.02. Never assign a
    // new date to it. The cell date identifies the day, not its short tab name.
    const collision=!monthly&&!exact&&!!wb.Sheets[md]
    const dest=monthly?ym.replace('-','.'):collision?day.replaceAll('-','.'):md
    const sheet=ctx.sheet||exact?.sheet||prev?.sheet||found[0]?.sheet||wb.SheetNames[0]
    const s=wb.Sheets[sheet]
    const out={sheet,notes:[],issues:[],stats:[],sections:[],rowGroups:[]}
    const unsupported=msg=>{out.issues.push(msg);return out}
    if(!s)return unsupported('선택한 양식 시트가 없습니다.')
    if(exact&&sheet!==exact.sheet)
      return unsupported('선택일의 시트가 이미 있습니다. '+exact.sheet+' 시트를 선택하거나 작성일을 바꾸세요.')
    if(!exact&&wb.Sheets[dest])return unsupported('같은 이름의 '+dest+' 시트가 있습니다. 원래 시트의 기간과 양식을 확인하세요.')
    if(collision)out.notes.push(md+' 시트가 이미 있어 새 시트에 연도를 함께 표시합니다.')
    if(report&&!/일일보고/.test(text(s,'B2')))return unsupported('총무 일일보고 표제를 찾지 못했습니다. 일자별 보고 시트를 선택하세요.')
    if(!report&&!/수입/.test(text(s,monthly?'K6':'E4')))return unsupported('경리일보 자금현황 표를 찾지 못했습니다. 날짜 또는 시트를 확인하세요.')
    const copy=!exact
    if(copy&&!monthly&&(s[addr]?.f||s[addr]?.F))return unsupported('작성일 칸에 수식이 있습니다. 날짜를 직접 입력할 수 있는 일보를 선택하세요.')
    // FormGrid only clears prior inputs on the first preview of a new sheet.
    // Later recalculations must keep the new entries, even equal-value ones.
    const preparingCopy=copy&&!ctx.edits?.length
    const val=a=>ctx.value(sheet,a),num=a=>number(val(a))
    const fields=(title,columns,rows,description)=>{if(rows.length)out.sections.push({title,columns,rows,description})}
    function group(role,title,rows,key,inputs,focus){
      out.rowGroups.push({role,title,rows,keys:[key],inputs:[...inputs],focus})
    }
    const oldFormula=[],clearOnCopy=new Set()
    const fixedAmount=a=>!!s[a]?.f&&!s[a].F&&/^[\d()+\-*/., ]+$/.test(s[a].f)
    function field(a,type='text',suggest,reason,clear=copy){
      const replaceConstant=copy&&clear&&type==='number'&&fixedAmount(a)
      if(replaceConstant)oldFormula.push(a)
      if(s[a]?.f&&!replaceConstant)return ctx.cell(sheet,a,type)
      if(preparingCopy&&clear&&suggest===undefined&&filled(s[a]?.v)&&val(a)===s[a].v){
        suggest='';reason='전일 기입 내용 비우기'
      }
      if(!copy&&suggest!==undefined&&filled(s[a]?.v)&&type!=='date'&&String(s[a].v)!==String(suggest))
        reason=(reason||'기준일 자료')+' · 원본 값과 다름'
      const c=ctx.cell(sheet,a,type,suggest,reason,replaceConstant)
      if(copy&&clear&&!c.locked&&a!==addr&&(filled(s[a]?.v)||replaceConstant))clearOnCopy.add(a)
      return c
    }
    function done(){
      if(oldFormula.length)out.issues.push('이전 거래 금액을 숫자 수식으로 입력한 '+oldFormula.slice(0,10).join(', ')+' 등은 새 시트에서 비웁니다. 셀을 참조하는 잠긴 수식은 유지합니다.')
      out.issues=[...new Set(out.issues)]
      if(out.sections.length){
        // Locked amounts still count as transactions on an existing sheet.
        // The picker checks the actual field lock before offering a free slot.
        out.rowGroups=out.rowGroups.filter(g=>g.rows.length)
        if(copy)out.clearOnCopy=[...clearOnCopy]
        const edited=new Set((ctx.edits||[]).filter(e=>!e.sheet||e.sheet===sheet).map(e=>e.addr))
        out.formulaCache=dailyCache(s,a=>clearOnCopy.has(a)&&!edited.has(a)?'':val(a),clearOnCopy)
      }
      return out
    }
    const helpers={out,s,ctx,day,ym,sources,sheet,copy,found,prev,field,fields,group,val,num,canFill:a=>!s[a]?.f||copy&&fixedAmount(a)}
    if(monthly){
      monthlyLedger(helpers)
    }else{
      const data=incomes(ctx,out)
      if(report)dailyReport(helpers,data)
      else hospitalLedger(helpers,data)
    }
    // A malformed form must never turn a failed copy into an edit of the original day.
    if(!out.sections.length)return done()
    if(!monthly)out.sections.unshift({title:'작성 기준일',columns:['항목','일자'],rows:[['작성일',field(addr,'date',day,'선택한 작성일')]]})
    if(copy){
      out.copyTo=dest
      out.notes.unshift(sheet+' 양식을 복제해 '+dest+' 시트를 추가합니다. 전일 거래는 지우고 기준일 자료를 채웁니다.')
      out.issues.unshift('복제 전에 계좌·상시 항목·대출 및 서식에 남아 있는 이전 날짜와 비고를 확인하세요.')
    }
    return done()
  }

  function hospitalLedger(h,data) {
    const {s,day,out,field,fields,num,sources,copy}=h
    const sums=totals(s,'G').filter(x=>x.first>=18)
    const heading=rowOf(s,'A',/지출내역/)
    const left=sums.filter(t=>t.total<heading),right=sums.filter(t=>t.first>heading)
    const [income,moving]=left,[pay,transfer]=right
    if(!income||!pay||left.length>2||right.length>2||left.length+right.length!==sums.length||
        moving?.first<=income.last||transfer?.first<=pay.last||
        [income,pay].some(t=>/대체|이체/.test(text(s,'A'+t.total)))){
      out.issues.push('수입·지출 합계 범위를 찾지 못했습니다. 금액을 제안하지 않습니다.')
      return
    }
    const prior=[...h.found,...(sources.ledger||[]).flatMap(b=>dated(b,'D3'))]
      .filter(r=>r.date<day&&text(r.s,'E4')==='수입').sort((a,b)=>b.date.localeCompare(a.date))[0]
    const subtotal=range(6,89).find(i=>/예금계|^총계/.test(text(s,'A'+i))&&s['E'+i]?.f)||15
    const accounts=range(5,subtotal-1).filter(i=>text(s,'A'+i))
    if(/예금계|^총계/.test(text(s,'A'+subtotal)))out.fundLayout={at:subtotal}
    const accountTag=i=>text(s,'A'+i).split('(')[0]
    const accountNames=new Set(accounts.flatMap(i=>[text(s,'A'+i),accountTag(i)]))
    const accountField=i=>field('A'+i,'text',undefined,undefined,!accountNames.has(text(s,'A'+i)))
    const receiptRows=range(income.first,income.last)
    const assigned=new Map(),suggestions=new Map()
    const bankDesc=['외래정산','중간정산','중도금','퇴원정산','간병비']
    const dateLabel=day.slice(5).replace('-','/')
    for(const channel of ['hana','kb','cash']){
      const entry=data[channel]
      const bank=channel==='hana'?'하나':'국민'
      const row=accounts.find(i=>channel==='cash'?/현금/.test(accountTag(i)):
        accountTag(i).includes(bank)&&/\(수입\)/.test(text(s,'A'+i)))
      if(!row||!entry)continue
      const total=entry.total
      suggestions.set(row,total)
      if(!entry.full&&channel!=='cash'){
        out.issues.push('계좌 세부 내역이 없는 입금입니다. 하단의 수납 분개는 직접 확인하세요.')
        continue
      }
      const parts=channel==='cash'?['병원비현금수입','간병비현금수입']:bankDesc
      for(const [idx,desc]of parts.entries()){
        const amount=entry.sums[channel==='cash'?3+idx:idx===4?9:4+idx]
        if(!amount)continue
        const line=receiptRows.find(i=>text(s,'B'+i).includes(desc)&&
          (channel==='cash'||text(s,'A'+i)===accountTag(row))&&h.canFill('G'+i)&&!assigned.has(i))
        if(line)assigned.set(line,[copy||!text(s,'B'+line)?dateLabel+' '+desc:undefined,amount])
        else out.issues.push(desc+' 입력 행을 식별하지 못했습니다. 계좌 합계와 수입명세의 차이를 확인하세요.')
      }
    }
    if(data.general)out.issues.push('은행이 지정되지 않은 입금은 경리일보에 자동 배분하지 않습니다. 계좌를 확인하세요.')
    if(data.cash)out.notes.push('현금은 수납일 기준 현금 계정에 제안했습니다. 은행에 옮긴 날은 실제 이체와 중복되지 않도록 조정하세요.')
    if(prior)out.notes.push('전일잔액은 '+prior.date+'의 같은 계정에서 전일잔액＋수입−지출로 이월합니다.')
    else out.issues.push('전일 시트를 찾지 못했습니다. 전일 금일잔액을 확인 후 입력하세요.')
    const opening=new Map()
    const funds=accounts.map(i=>{
      const p=prior&&range(5,88).find(j=>text(prior.s,'A'+j)===text(s,'A'+i))
      if(p && numeric(prior.s['D'+p]?.v)){
        const before=number(prior.s['D'+p].v)+number(prior.s['E'+p]?.v)-number(prior.s['F'+p]?.v)
        opening.set(i,before)
        if(numeric(prior.s['G'+p]?.v)&&before!==number(prior.s['G'+p]?.v))
          out.issues.push('전일 G'+p+' 잔액과 재계산액이 다릅니다. 원장을 확인하세요.')
      }
      if(prior&&!opening.has(i))out.issues.push('D'+i+'의 전일잔액을 확인하세요.')
      return [label(s,'A'+i),field('D'+i,'number',opening.get(i),'직전 장부 같은 계정 이월'),
        field('E'+i,'number',suggestions.get(i),'기준일 입금 합계'),field('F'+i,'number'),num('D'+i)+num('E'+i)-num('F'+i)]
    })
    for(const i of [subtotal,subtotal+1]){
      const rows=accounts.filter(n=>n>=6||i===subtotal+1)
      if(rows.every(r=>opening.has(r))&&!s['D'+i]?.f)funds.push([label(s,'A'+i),field('D'+i,'number',sum(rows,r=>opening.get(r)),'잔액 이월 합계'),'자동 합계','자동 합계',sum(rows,r=>num('D'+r)+num('E'+r)-num('F'+r))])
    }
    fields('계정별 자금 현황',['계정','전일잔액','수입','지출','금일잔액'],funds,'계좌별 수입은 거래 구분을 확인하고 지출과 이체는 실제 계좌에 배분하세요.')
    const fixed=range(5,16).filter(i=>numeric(s['I'+i]?.v)||s['I'+i]?.f)
    fields('대출·예금 잔액',['행','종류','금액','비고'],fixed.map(i=>[
      i,label(s,'H'+i),field('I'+i,'number',undefined,undefined,false),field('J'+i,'text',undefined,undefined,false)
    ]),'거래금액과 별개인 원본 잔액을 표시합니다. 변동 사항을 확인하세요.')
    const outItems=[]
    for(const wb of sources.monthly||[]){
      for(const name of wb.SheetNames.filter(n=>/지출/.test(n))){
        const t=wb.Sheets[name]
        if(!text(t,'B4').includes('지출')||!text(t,'E4').includes('금액'))continue
        for(let j=5;j<=lastRow(t);j++)if(dateOf(t['B'+j]?.v,wb)===day&&numeric(t['E'+j]?.v))
          outItems.push([label(t,'F'+j),label(t,'C'+j),label(t,'D'+j),number(t['E'+j].v)])
        if(outItems.length)break
      }
      if(outItems.length)break
    }
    const entryRows=range(pay.first,pay.last)
    const room=entryRows.filter(i=>h.canFill('G'+i)&&(copy||!['B','D','E','G'].some(c=>filled(s[c+i]?.v))))
    if(outItems.length&&(!copy&&entryRows.some(i=>filled(s['G'+i]?.v)))){
      out.issues.push('기존 지출이 있어 중복 입력을 피했습니다. 월 장부와 직접 대조하세요.')
      outItems.length=0
    }
    if(outItems.length>room.length)out.issues.push('지출 기입 한도를 '+(outItems.length-room.length)+'건 초과했습니다. 엑셀에서 추가하세요.')
    const byRow=new Map(room.map((i,k)=>[i,outItems[k]]))
    h.group('income','수입내역',receiptRows,'G','ABDGH','B')
    if(moving)h.group('moveIn','예금대체 입금',range(Math.max(income.total+1,moving.first),moving.last),'G','ABGH','B')
    h.group('expense','지출내역',entryRows,'G','ABDEGHJ','B')
    if(transfer)h.group('moveOut','예금대체 출금',range(Math.max(pay.total+1,transfer.first),transfer.last),'G','ABGH','B')
    // Some copies have a few spare lines outside SUM. Reset stale values
    // there as well, but never allocate a new transaction to those lines.
    const spare=range(pay.last+1,pay.total-1).filter(i=>['A','B','D','E','G','H','J'].some(c=>filled(s[c+i]?.v)))
    const expenseColumns=['행','계정','과목','거래처','내역','금액','계좌','비고']
    const expenseLine=i=>{
      const x=byRow.get(i),why='당일 수입지출 장부'
      return [i,field('A'+i),field('B'+i,'text',x?.[0],why),field('D'+i,'text',x?.[1],why),
        field('E'+i,'text',x?.[2],why),field('G'+i,'number',x?.[3],why),field('H'+i),field('J'+i)]
    }
    fields('지출 명세',expenseColumns,entryRows.map(expenseLine),'입력한 거래를 상단 계정별 지출과 맞춰 주세요. 원본의 집계 수식에 포함된 행입니다.')
    fields('지출 합계 제외 행',expenseColumns,spare.map(expenseLine),'원본 합계 범위 밖의 행입니다. 지출 명세 안에 입력하세요.')
    fields('수입 명세',['행','계정','내역','세부','금액','비고'],receiptRows.map(i=>{
      const pair=assigned.get(i),old=text(s,'B'+i)
      const replaced=copy&&!fixedIncome.has(old)
      const category=replaced?old.match(paymentType)?.[0]:undefined
      const desc=field('B'+i,'text',pair?.[0]||(h.ctx.edits?.length?undefined:category),'수납 구분',replaced)
      if(category)desc.copyDefault=category
      return [i,accountField(i),desc,field('D'+i,'text',undefined,undefined,!fixedDetails.has(text(s,'D'+i))),
        field('G'+i,'number',pair?.[1],'당일 수납 분류'),field('H'+i)]
    }),'이전 장부의 계정과 거래 항목을 검토하세요. 수납자명 대신 날짜와 정산 구분을 제안합니다.')
    const transfers=[]
    const append=(start,block,side)=>{
      for(let i=start;i<block.total;i++)if(!s['G'+i]?.f||!text(s,'A'+i).includes('총계')){
        const counted=i>=block.first&&i<=block.last
        transfers.push([counted?side:side+' (합계 제외)',i,counted?accountField(i):field('A'+i),
          field('B'+i),field('G'+i,'number'),field('H'+i)])
      }
    }
    if(moving)append(income.total+1,moving,'입금')
    if(transfer)append(pay.total+1,transfer,'출금')
    fields('계좌 간 이동',['구분','행','계정','내역','금액','비고'],transfers,'각 계좌의 입출금과 별도 합계 수식에 맞춰 입력하세요.')
    const total=c=>sum(accounts,i=>num(c+i))
    const incomeDetail=sum(receiptRows,i=>num('G'+i)), payDetail=sum(entryRows,i=>num('G'+i))
    const transfersIn=moving?sum(range(Math.max(income.total+1,moving.first),moving.last),i=>num('G'+i)):0
    const transfersOut=transfer?sum(range(Math.max(pay.total+1,transfer.first),transfer.last),i=>num('G'+i)):0
    if(total('E')!==incomeDetail+transfersIn)out.issues.push('상단 수입과 수입명세·계좌이동 입금 합계가 다릅니다.')
    if(total('F')!==payDetail+transfersOut)out.issues.push('상단 지출과 지출명세·계좌이동 출금 합계가 다릅니다.')
    if(transfersIn!==transfersOut)out.issues.push('계좌 간 이체 입금과 출금 합계를 맞춰 주세요.')
    if(transfer&&transfer.first!==pay.total+1)out.issues.push('원본 이체 합계는 G'+transfer.first+'부터 집계합니다. 앞쪽 이체 행이 빠지는지 확인하세요.')
    out.stats.push(['전일잔액',total('D'),'원'],['수입',total('E'),'원'],['지출',total('F'),'원'],['금일잔액',total('D')+total('E')-total('F'),'원'])
  }


  function dailyReport(h,data) {
    const {s,day,sources,copy,field,fields,num,out}=h
    const [inc,exp]=totals(s,'D').filter(t=>t.first>=15)
    const card=totals(s,'E').find(t=>t.first>(exp?.total||0))
    if(!inc||!exp||!card||exp.first<=inc.total) {
      out.issues.push('수입·지출·카드 합계 수식 위치를 확인할 수 없습니다. 일일보고 시트를 확인하세요.')
      return
    }
    const ledgers=(sources.ledger||[]).flatMap(b=>dated(b,'D3')).filter(r=>r.date===day&&text(r.s,'E4')==='수입')
    const daily=ledgers.length===1?ledgers[0].s:null
    if(ledgers.length>1)out.issues.push('같은 날의 경리일보가 여러 개입니다. 중복 집계를 피하려면 한 개만 연결하세요.')
    if(!ledgers.length)out.issues.push('같은 날의 경리일보가 없습니다. 카드 수입과 지출 명세를 확인하세요.')
    const account=[data.hana,data.kb,data.general].filter(Boolean)
    const medical=account.length?sum(account,x=>x.medical):undefined
    const care=sum(account,x=>x.care)+(data.cash?.care||0)
    if(care)out.notes.push('병원비는 간병비를 제외한 금액입니다. 별도 간병 수납액은 '+care.toLocaleString('ko-KR')+'원입니다. 보고 기준에 맞게 확인하세요.')
    const incomeRows=range(inc.first,inc.last)
    const ledgerCard=daily?rowOf(daily,'B',/^카드수입$/,20):0
    const ledgerIncome=daily&&totals(daily,'G').find(t=>t.first>=20)
    function byDescription(re){
      if(!ledgerIncome)return
      const r=range(ledgerIncome.first,ledgerIncome.last).filter(i=>re.test(text(daily,'B'+i))&&numeric(daily['G'+i]?.v))
      return r.length?sum(r,i=>number(daily['G'+i].v)):undefined
    }
    const incomeData=incomeRows.map(i=>{
      const desc=text(s,'C'+i)
      let suggestion,why
      if(/병원비계좌수입|계좌병원비/.test(desc)){
        suggestion=medical??byDescription(/외래정산|중간정산|중도금|퇴원정산/)
        why=medical!==undefined?'병원비 계좌 합계 · 간병비 제외':'당일 경리일보 계좌 정산 명세'
      }else if(/병원비현금수입|현금병원비/.test(desc)){
        suggestion=data.cash?.medical??byDescription(/병원비현금수입|양방현금수입|한방현금수입/)
        why=data.cash?'현금 진료비 합계 · 간병비 제외':'경리일보 현금 입금액 · 실제 수납일 확인'
      }else if(desc==='카드수입'&&ledgerCard&&numeric(daily['G'+ledgerCard]?.v)){
        suggestion=number(daily['G'+ledgerCard].v);why='당일 경리일보 카드수입'
      }
      if(!copy&&suggestion!==undefined&&filled(s['D'+i]?.v)&&suggestion!==number(s['D'+i]?.v))
        out.issues.push('D'+i+'의 원본 수입과 당일 집계액이 다릅니다. 입금일과 보고 기준을 확인하세요.')
      return [i,field('C'+i,'text',undefined,undefined,!fixedIncome.has(desc)),field('D'+i,'number',suggestion,why),field('E'+i)]
    })
    fields('수입 보고',['행','항목','금액','비고'],incomeData,'기준일에 입금된 병원비와 경리일보의 카드수입을 구분했습니다. 법인카드 사용액은 수입에 포함하지 않습니다.')
    const costs=[]
    const ledgerExp=daily&&totals(daily,'G').find(t=>t.first>rowOf(daily,'A',/지출내역/))
    if(ledgerExp)for(const i of range(ledgerExp.first,ledgerExp.last)){
      if(!numeric(daily['G'+i]?.v))continue
      costs.push({desc:label(daily,'B'+i)||label(daily,'E'+i)||'지출',amount:number(daily['G'+i].v),memo:label(daily,'E'+i)})
    }
    const expRows=range(exp.first,exp.last)
    const inserts=new Map()
    for(const item of costs){
      const free=r=>!inserts.has(r)&&h.canFill('D'+r)
      const row=expRows.find(r=>free(r)&&text(s,'C'+r)===clean(item.desc))||
        expRows.find(r=>free(r)&&!filled(s['C'+r]?.v)&&!filled(s['D'+r]?.v))||
        (copy?expRows.find(free):undefined)
      if(row)inserts.set(row,item)
    }
    if(costs.length>inserts.size)out.issues.push('지출 명세 중 '+(costs.length-inserts.size)+'건이 양식에 들어가지 않습니다. 엑셀에서 조정하세요.')
    fields('지출 보고',['행','항목','금액','비고'],expRows.map(i=>{
      const item=inserts.get(i),why='당일 경리일보 지출 명세'
      return [i,field('C'+i,'text',item?.desc,why),field('D'+i,'number',item?.amount,why),field('E'+i,'text',item?.memo,why)]
    }),'같은 날짜 경리일보의 지출 명세를 우선 사용합니다. 이미 적힌 지출과 중복되지 않는지 확인하세요.')
    const extra=range(exp.total+1,card.first-2).filter(i=>text(s,'C'+i)&&numeric(s['E'+i]?.v))
    fields('기타 잔액',['행','내역','금액'],extra.map(i=>[
      i,label(s,'C'+i),field('E'+i,'number',undefined,undefined,false)
    ]),'기존 양식에 있는 대출 등의 잔액입니다. 변경사항을 직접 반영하세요.')
    const cards=[]
    for(const wb of sources.card||[]){
      for(const ws of Object.values(wb.Sheets)){
        if(!text(ws,'E1').includes('일자')||!text(ws,'F1').includes('금액')||!text(ws,'H1').includes('사용'))continue
        for(let r=2;r<=lastRow(ws);r++){
          if(dateOf(ws['E'+r]?.v,wb)!==day||!numeric(ws['F'+r]?.v))continue
          cards.push([label(ws,'H'+r)||label(ws,'G'+r),label(ws,'D'+r),number(ws['F'+r].v),label(ws,'G'+r)])
        }
      }
      if(cards.length)break
    }
    const cardRows=range(card.first,card.last), cardSlots=cardRows.filter(i=>h.canFill('E'+i))
    if(!cards.length)out.notes.push('해당 사용일의 법인카드 내역이 없습니다. 사용월과 청구월이 다를 수 있습니다.')
    if(cards.length>cardSlots.length)out.issues.push('법인카드 '+(cards.length-cardSlots.length)+'건이 기입 가능한 행을 초과했습니다.')
    fields('법인카드 사용',['행','사용 내역','부서','금액','비고'],cardRows.map(i=>{
      const item=cards[cardSlots.indexOf(i)]
      return [i,...['B','D','E','F'].map((c,j)=>field(c+i,c==='E'?'number':'text',item?.[j],'당일 법인카드 사용 내역'))]
    }),'카드 원장의 사용일 기준으로 작성합니다. 취소·부분 결제는 증빙과 대조하세요.')
    const staff={join:[],leave:[]}
    for(const b of sources.staff||[]){
      for(const [key,rx,col]of [['join',/^입사자\(전체\)/,'E'],['leave',/^퇴사자\(전체\)/,'F']]){
        const ws=b.Sheets[b.SheetNames.find(n=>rx.test(clean(n)))]
        if(!ws||!text(ws,'B3').includes('성명')||!text(ws,'C3').includes('부서'))continue
        for(let i=4;i<=lastRow(ws);i++){
          if(dateOf(ws[col+i]?.v,b)!==day)continue
          const row=[label(ws,'C'+i),label(ws,'B'+i),label(ws,'D'+i)]
          if(row[1])staff[key].push(row)
        }
      }
      if(staff.join.length||staff.leave.length)break
    }
    for(const [k,title]of [['join','입사자'],['leave','퇴사자']]){
      const start=rowOf(s,'B',new RegExp('^'+title+'$'),1,inc.first-1)
      if(!start)continue
      const block=s['!merges']?.find(m=>m.s.r===start-1&&m.s.c===1)
      const last=block?block.e.r+1:start
      h.group(k==='join'?'join':'exit',title,range(start,last),'D','CDE','D')
      if(staff[k].length>last-start+1)out.issues.push(title+' 인원이 양식의 빈 행보다 많습니다.')
      fields(title,['행','부서','성명','비고'],range(start,last).map(i=>[
        i,...['C','D','E'].map((c,j)=>field(c+i,'text',staff[k][i-start]?.[j],'입퇴사 전체 명부의 해당일 변동'))
      ]))
    }
    // Use the printed labels, since a one-person block need not be merged
    // and inserting leave rows can shift both the staff and finance sections.
    const staffHead=rowOf(s,'B',/^구분$/,10,inc.first-1)
    // Some older sheets use blank merged B cells for the same two blocks.
    const merged=(s['!merges']||[]).filter(m=>m.s.c===1&&m.e.c===1&&m.s.r>=7&&m.e.r<staffHead-1&&m.e.r>m.s.r)
      .map(m=>m.s.r+1).sort((a,b)=>a-b)
    const first=rowOf(s,'B',/^당일휴가$/,6,staffHead-1)||(merged.length===2&&merged[0])
    const second=rowOf(s,'B',/^익일휴가$/,first+1,staffHead-1)||(merged.length===2&&merged[1])
    if(first&&second&&staffHead){
      const yesterday=ymd(new Date(Date.parse(day)-86400000))
      const prior=h.found.find(r=>r.date===yesterday)?.s
      const priorStart=prior&&rowOf(prior,'B',/^익일휴가$/)
      const priorHead=priorStart&&rowOf(prior,'B',/^구분$/,priorStart+1)
      const carry=priorStart&&priorHead>priorStart?range(priorStart,priorHead-1).filter(i=>text(prior,'D'+i)):[]
      for(const [title,start,end]of [['당일 휴가',first,second-1],['익일 휴가',second,staffHead-1]]){
        h.group(start===first?'leave':'nextLeave',title,range(start,end),'D','CDEF','D')
        fields(title,['행','부서','성명','기간','비고'],range(start,end).map(i=>{
          const from=start===first?carry[i-first]:undefined
          return [i,...['C','D','E','F'].map(c=>field(c+i,'text',from?label(prior,c+from):undefined,'전일 보고의 익일 휴가'))]
        }))
      }
    }
    h.group('income','수입',incomeRows,'D','CDE','C')
    h.group('expense','지출',expRows,'D','CDE','C')
    h.group('card','법인카드 사용내역',cardRows,'E','BDEF','B')
    out.rowGroups.sort((a,b)=>a.rows[0]-b.rows[0])
    const income=sum(incomeRows,i=>num('D'+i)),expenses=sum(expRows,i=>num('D'+i)),cardSum=sum(cardRows,i=>num('E'+i))
    out.stats.push(['수입',income,'원'],['지출',expenses,'원'],['법인카드',cardSum,'원'],['입퇴사',staff.join.length+staff.leave.length,'명'])
  }


  const bankName=v=>clean(v).replace(/새마을금고/g,'새마을').replace(/은행|[()]/g,'')
  const monthPeriod=ym=>{
    const [year,mo]=ym.split('-'),last=new Date(Date.UTC(+year,+mo,0)).getUTCDate()
    return year+'년 '+mo+'월 01일 ~ '+year+'년 '+mo+'월 '+last+'일'
  }
  const monthTitle=(ws,ym)=>label(ws,'A5').replace(/\d{4}\s*년.+$/,monthPeriod(ym))
  const monthNumber=v=>Number.isSafeInteger(v)?v:filled(v)?NaN:0
  const cashFormula=c=>c?.f&&!c.F&&/^[\d()+\-*/., ]+$/.test(c.f)
  const monthTab=name=>name.replace('.','-').replace(/-(\d)$/,'-0$1')
  const monthName=n=>/^\d{4}[.-]\d\d?$/.test(n)
  function monthLayout(s){
    if(!s||s['!protect']||text(s,'K6')!=='수입'||text(s,'O6')!=='지출'||!/잔액/.test(text(s,'G6')))return
    const end=rowOf(s,'A',/예금계|^총계/,8,89),blocks=totals(s,'S').filter(t=>t.first>=14)
    if(!end||blocks.length!==2||blocks[1].first<=blocks[0].total)return
    const accounts=range(7,end-1).filter(i=>text(s,'A'+i))
    const tags=new Map()
    for(const i of accounts){
      const key=bankName(text(s,'A'+i))
      if(!key||tags.has(key)||s['A'+i].f||s['A'+i].F)return
      tags.set(key,i)
    }
    // The two monthly forms use actual vertical merges for account groups.
    // A blank outside such a merge does not inherit a preceding bank.
    const anchors=new Map()
    for(const {s:start,e} of s['!merges']||[])if(start.c===0&&e.c<=1&&start.r!==e.r&&start.r>=13)
      for(let i=start.r+1;i<=Math.min(e.r+1,350);i++)anchors.set(i,start.r+1)
    return {end,blocks,accounts,tags,anchor:r=>'A'+(anchors.get(r)||r)}
  }
  function monthSource(ctx){
    if(![1,3].includes(ctx.g)||ctx.siteConflict||ctx.legacy)return
    const {wb,ym}=ctx
    const find=key=>{
      const found=wb.SheetNames.filter(n=>monthName(n)&&monthTab(n)===key)
      return found.length===1&&!wb.Workbook?.Sheets?.[wb.SheetNames.indexOf(found[0])]?.Hidden?found[0]:''
    }
    const prior=new Date(Date.parse(ym+'-01')-86400000).toISOString().slice(0,7)
    const sheet=find(ym),previous=find(prior)
    if(!sheet||!previous)return
    const s=wb.Sheets[sheet],p=wb.Sheets[previous],m=monthLayout(s),old=monthLayout(p)
    if(!m||!old||m.end!==old.end||JSON.stringify(m.blocks)!==JSON.stringify(old.blocks)||
      s.A5?.f||s.A5?.F||!/\d{4}\s*년.*월.*일/.test(label(s,'A5')))return
    const same=a=>s[a]?.f===p[a]?.f&&s[a]?.F===p[a]?.F&&(s[a]?.v??'')===(p[a]?.v??'')
    for(let r=7;r<m.blocks[0].first;r++)for(const c of 'AGKOS')if(!same(c+r))return
    const clear=[],sums={K:new Map(),O:new Map()},balances=new Map()
    let count=0,proof=0
    for(const [idx,{first,last}] of m.blocks.entries()){
      const side=idx?'O':'K'
      let removed=0
      for(let r=first;r<=last;r++){
        const a=m.anchor(r),date=dateOf(s['C'+r]?.v,wb),amount=monthNumber(s['S'+r]?.v)
        if(!same(a)||a!==old.anchor(r)||!Number.isSafeInteger(amount))return
        if(!date&&amount===0)continue
        if(!date||date.slice(0,7)>ym)return
        if(date.startsWith(ym)){
          if(amount===0)continue
          const account=m.tags.get(bankName(text(s,a)))
          if(!account||s['S'+r]?.f&&!cashFormula(s['S'+r]))return
          sums[side].set(account,(sums[side].get(account)||0)+amount)
          continue
        }
        const cells=Array.from('CGKSW',c=>c+r)
        if(!cells.every(same))return
        for(const addr of cells){
          const c=s[addr]
          if(c?.F||c?.f&&!(addr==='S'+r&&cashFormula(c))||c?.t==='e'||c?.t==='b'||c?.l)return
          if(filled(c?.v)||c?.f)clear.push(addr)
        }
        if(date.startsWith(prior)&&amount)proof++
        count++
        removed+=amount
      }
      if(removed!==sum(m.accounts,r=>monthNumber(s[side+r]?.v)))return
    }
    if(!proof)return
    for(const i of m.accounts){
      const amount=monthNumber(p['G'+i]?.v)+monthNumber(p['K'+i]?.v)-monthNumber(p['O'+i]?.v)
      if(!Number.isSafeInteger(amount)||filled(p['S'+i]?.v)&&p['S'+i].v!==amount)return
      balances.set(i,amount)
    }
    const summary={rows:count,clear,period:ym,previous}
    const patches=[]
    function set(addr,raw){
      const c=s[addr]
      if((c?.v??'')===raw)return true
      if(c?.f||c?.F||c?.l||['b','e'].includes(c?.t)||typeof raw==='number'&&!Number.isSafeInteger(raw))return false
      patches.push({sheet,addr,raw,source:'자동 합계'})
      return true
    }
    if(!set('A5',monthTitle(s,ym)))return
    for(const [i,amount] of balances){
      if((filled(s['G'+i]?.v)||amount)&&!set('G'+i,amount))return
      for(const c of ['K','O'])if(!set(c+i,sums[c].get(i)??''))return
    }
    for(const i of [m.end,m.end+1]){
      if(!s['S'+i]?.f||!filled(s['G'+i]?.v)||s['G'+i]?.f)continue
      const deposit=i===m.end&&/예금계/.test(text(s,'A'+i))
      if(!set('G'+i,sum(m.accounts.filter(r=>!deposit||r!==7),r=>balances.get(r))))return
    }
    return {summary,sheet,patches}
  }
  function monthAccounts(ctx,model,edits){
    const result={edits:[],issues:[]}
    const {sheet,copyTo}=model,ws=ctx.wb.Sheets[sheet],m=monthLayout(ws)
    if(!m||ctx.siteConflict||!model.sections.length||monthTab(copyTo||sheet)!==ctx.ym||
      ctx.wb.Workbook?.Sheets?.[ctx.wb.SheetNames.indexOf(sheet)]?.Hidden)return result
    const changes=new Map(edits.filter(e=>e.sheet===sheet).map(e=>[e.addr,e]))
    const cleared=new Set(copyTo?model.clearOnCopy:[])
    const value=a=>changes.has(a)?changes.get(a).raw:cleared.has(a)?'':ws[a]?.v
    const manual=a=>changes.get(a)?.source==='직접 입력'
    if(m.accounts.some(i=>changes.has('A'+i)))return result
    const serial=Date.parse(ctx.day)/86400000+25569-(ctx.wb.Workbook?.WBProps?.date1904?1462:0)
    const canSet=a=>{
      const c=ws[a],pos=XLSX.utils.decode_cell(a)
      return !c?.f&&!c?.F&&!c?.l&&!['e','b'].includes(c?.t)&&(!ctx.legacy||c)&&
        !ws['!cols']?.[pos.c]?.hidden&&!ws['!rows']?.[pos.r]?.hidden&&
        !(ws['!merges']||[]).some(({s,e})=>s.r<=pos.r&&pos.r<=e.r&&s.c<=pos.c&&pos.c<=e.c&&(s.r!==pos.r||s.c!==pos.c))
    }
    for(const [idx,{first,last}] of m.blocks.entries()){
      const side=idx?'O':'K',title=idx?'지출':'수입'
      const changed=r=>manual('C'+r)||manual('S'+r)||manual(m.anchor(r))
      const details=range(first,last)
      if(!details.some(changed))continue
      const before=new Map(),after=new Map(),touched=new Set(),patch=[]
      let unsafe=false
      for(const r of details){
        const a=m.anchor(r),c='C'+r,v='S'+r
        for(const prior of copyTo?[false]:[true,false]){
          const read=prior?addr=>ws[addr]?.v:value,amount=read(v)
          if(!filled(amount)||amount===0)continue
          const k=m.tags.get(bankName(read(a)))
          let when=dateOf(read(c),ctx.wb)
          if(!prior&&k&&manual(v)&&!manual(c)&&!filled(read(c))&&(copyTo||!filled(ws[v]?.v))&&
            !ws[c]?.f&&!ws[c]?.F&&(!ctx.legacy||ws[c])&&Number.isSafeInteger(amount)){
            when=ctx.day
            patch.push({sheet,addr:c,raw:serial,source:'자동 합계'})
          }
          if(!k||!when.startsWith(ctx.ym)||!Number.isSafeInteger(amount)||ws[a]?.f||ws[c]?.f||
            ws[v]?.f&&!cashFormula(ws[v])||ws[v]?.F){
            unsafe=true;break
          }
          if(changed(r))touched.add(k)
          const sums=prior?before:after
          sums.set(k,(sums.get(k)||0)+amount)
        }
      }
      if(!unsafe)for(const i of touched){
        const addr=side+i,entry=changes.get(addr),raw=after.get(i)??''
        if(value(addr)===raw||!filled(value(addr))&&raw==='')continue
        if(!canSet(addr)||entry&&entry.source!=='이전 자료 비움'||raw!==''&&!Number.isSafeInteger(raw)||
          !copyTo&&monthNumber(value(addr))!==(before.get(i)||0)){
          unsafe=true;break
        }
        patch.push({sheet,addr,raw,source:'자동 합계'})
      }
      if(unsafe)result.issues.push('계정별 '+title+' 합계를 유지했습니다. 거래일·계정과 기존 합계를 확인하세요.')
      else result.edits.push(...patch)
    }
    return result
  }

  function monthlyLedger(h) {
    const {s,field,fields,ym,day,prev,num,val,out}=h
    const openingEnd=rowOf(s,'A',/예금계|^총계/,8,89)
    const blocks=totals(s,'S').filter(t=>t.first>=14)
    if(!openingEnd||blocks.length<2||blocks[1].first<=blocks[0].total) {
      out.issues.push('월별 경리일보의 계정·수입·지출 합계 위치가 다릅니다. 다른 시트를 선택하세요.')
      return
    }
    const title=label(s,'A5'),newTitle=monthTitle(s,ym)
    fields('작성 기간',['항목','문구'],[['대상월',field('A5','text',newTitle!==title?newTitle:undefined,'대상월 실제 말일',false)]])
    if(newTitle!==String(val('A5')??'').trim())out.issues.push('기간 표기와 대상월을 확인하세요. 실제 말일로 제안합니다.')
    const accounts=range(7,openingEnd-1).filter(i=>text(s,'A'+i))
    const slot=range(8,openingEnd-1).find(i=>s['!rows']?.[i-1]?.hidden&&
      [...'ABCDEFGHIJKLMNOPQRSTUV'].every(c=>s[c+i]?.v==null&&!s[c+i]?.f))
    out.fundLayout={at:openingEnd,slot,income:blocks[0],expense:blocks[1]}
    const bankKey=bankName
    const accountNames=new Set(accounts.map(i=>bankKey(text(s,'A'+i))))
    const ambiguous=accountNames.size!==accounts.length||accountNames.has('')
    if(ambiguous)out.issues.push('자금현황의 계좌명이 중복되거나 비어 있어 계정별 수입·지출 자동 합계를 보류했습니다.')
    const totalsByAccount={}
    const old=[]
    for(const [index,b] of blocks.slice(0,2).entries()){
      const rows=[]
      h.group(index?'expense':'income',index?'지출내역':'수입내역',range(b.first,b.last),'S','ACGKSW','G')
      let account='',originalAccount=''
      for(const i of range(b.first,b.last)){
        if(clean(val('A'+i)))account=bankKey(val('A'+i))
        if(text(s,'A'+i))originalAccount=bankKey(text(s,'A'+i))
        const when=dateOf(val('C'+i),h.ctx.wb)
        if(when&&when.slice(0,7)!==ym)old.push('C'+i)
        // If the last transaction moves away from an account, offer zero
        // for its old subtotal rather than leaving the prior amount in place.
        if(!ambiguous&&!h.copy&&originalAccount&&(originalAccount!==account||when.slice(0,7)!==ym)&&
           dateOf(s['C'+i]?.v,h.ctx.wb).slice(0,7)===ym){
          const oldKey=accounts.find(j=>bankKey(text(s,'A'+j))===originalAccount)
          if(oldKey!==undefined)totalsByAccount[oldKey] ||= [0,0]
        }
        if(!ambiguous&&account&&when?.slice(0,7)===ym){
          const key=accounts.find(j=>bankKey(text(s,'A'+j))===account)
          if(key!==undefined){
            const bucket=totalsByAccount[key] ||= [0,0]
            bucket[index]+=num('S'+i)
          }
        }
        rows.push([i,field('A'+i,'text',undefined,undefined,!accountNames.has(bankKey(text(s,'A'+i)))),
          field('C'+i,'date',!filled(val('C'+i))&&num('S'+i)?day:undefined,'입력한 금액의 기준일'),
          field('G'+i),field('K'+i),field('S'+i,'number'),field('W'+i)])
      }
      fields(index?'지출 내역':'수입 내역',['행','계정','날짜','항목','내용','금액','비고'],rows,'다른 달 거래는 계정별 자동 합산에서 제외됩니다. 계정 구분이 동일한 행은 바로 위 구분을 따릅니다.')
    }
    if(old.length)out.issues.push('대상월과 다른 날짜가 '+old.length+'곳입니다. '+old.slice(0,6).join(', ')+' 등을 확인하세요.')
    const openings=new Map()
    const funds=accounts.map(i=>{
      const j=prev&&accounts.find(r=>text(prev.s,'A'+r)===text(s,'A'+i))
      const opening=j&&numeric(prev.s['G'+j]?.v)?number(prev.s['G'+j].v)+number(prev.s['K'+j]?.v)-number(prev.s['O'+j]?.v):undefined
      if(opening!==undefined)openings.set(i,opening)
      return [label(s,'A'+i),field('G'+i,'number',opening,'직전 월 시트 잔액'),field('K'+i,'number',totalsByAccount[i]?.[0],'대상월 계정별 수입'),
        field('O'+i,'number',totalsByAccount[i]?.[1],'대상월 계정별 지출'),num('G'+i)+num('K'+i)-num('O'+i)]
    })
    const depositTotal=/예금계/.test(text(s,'A'+openingEnd))
    for(const i of [openingEnd,openingEnd+1]){
      if(!s['S'+i]?.f||s['G'+i]?.f)continue
      const included=accounts.filter(r=>!(i===openingEnd&&depositTotal&&r===7))
      const amount=prev?sum(included,r=>openings.get(r)||0):undefined
      funds.push([label(s,'A'+i),field('G'+i,'number',amount,'직전 월 계좌 합계'),'자동 합계','자동 합계',
        sum(included,r=>num('G'+r)+num('K'+r)-num('O'+r))])
    }
    fields('계정별 자금 현황',['계정','전일잔액','수입','지출','금일잔액'],funds,'직전 월 잔액과 이달 거래를 대조한 뒤 적용하세요.')
    const total=c=>sum(accounts,i=>num(c+i))
    for(const [j,b] of blocks.slice(0,2).entries())if(total(j?'O':'K')!==sum(range(b.first,b.last),i=>num('S'+i)))
      out.issues.push((j?'지출':'수입')+'의 계정 합계와 금액 합계가 다릅니다. 날짜와 거래 구분을 확인하세요.')
    out.notes.push('월별 장부입니다. 대상월에 기록된 입출금만 계정별로 모으고 매입·매출은 현금 입출금으로 가정하지 않습니다.')
    out.stats.push(['전일잔액',total('G'),'원'],['수입',total('K'),'원'],['지출',total('O'),'원'],['금일잔액',total('G')+total('K')-total('O'),'원'])
  }
  // Reconcile explicit transaction/account pairs in the hospital daily
  // journal. Never carry a bank code down a column or allocate a transfer.
  function accountEdits(ctx,model,edits){
    if([1,3].includes(ctx.g))return monthAccounts(ctx,model,edits)
    const result={edits:[],issues:[]}
    const {sheet,copyTo,rowGroups}=model,s=ctx.wb.Sheets[sheet]
    if(ctx.g!==2||ctx.siteConflict||!model.sections.length||!rowGroups?.length||!s||s['!protect']||
      ctx.wb.Workbook?.Sheets?.[ctx.wb.SheetNames.indexOf(sheet)]?.Hidden||
      text(s,'E4')!=='수입'||text(s,'F4')!=='지출')return result
    const changes=new Map(edits.filter(e=>e.sheet===sheet).map(e=>[e.addr,e]))
    const cleared=new Set(copyTo?model.clearOnCopy:[])
    const value=a=>changes.has(a)?changes.get(a).raw:cleared.has(a)?'':s[a]?.v
    if(dateOf(value('D3'),ctx.wb)!==ctx.day)return result
    const funds=model.sections.find(x=>x.title==='계정별 자금 현황')
    if(!funds)return result
    const tags=new Map(),rows=new Map()
    for(const [,opening,incoming,outgoing] of funds.rows){
      if(!incoming?.addr||!outgoing?.addr)continue
      const i=Number(opening.addr.slice(1)),name=text(s,'A'+i),tag=name.split('(')[0]
      if(changes.has('A'+i)||s['A'+i]?.f||s['A'+i]?.F)return result
      if(!tag||/합계|총계|예금계|가용현금/.test(tag))continue
      tags.set(tag,tags.has(tag)?null:i)
      rows.set(i,{name,E:incoming,F:outgoing})
    }
    const resolve=v=>{
      const name=clean(v),tag=name.split('(')[0],i=tags.get(tag)
      return i&&(name===tag||name===rows.get(i).name)?i:0
    }
    const manual=a=>changes.get(a)?.source==='직접 입력'
    for(const [side,role,move,title] of [['E','income','moveIn','수입'],['F','expense','moveOut','지출']]){
      const detail=rowGroups.find(g=>g.role===role)?.rows
      if(!detail?.some(r=>manual('G'+r)||manual('A'+r)))continue
      const movement=rowGroups.find(g=>g.role===move)?.rows||[]
      if(movement.some(r=>filled(value('G'+r))&&value('G'+r)!==0||!copyTo&&filled(s['G'+r]?.v)&&s['G'+r].v!==0)){
        result.issues.push('예금대체 내역이 있어 상단 '+title+'은 계정별로 확인하세요.')
        continue
      }
      const before=new Map(),after=new Map(),touched=new Set(),unknown=[]
      let unsafe=false
      for(const r of detail){
        const a='A'+r,g='G'+r
        const changed=manual(a)||manual(g)
        for(const prior of copyTo?[false]:[true,false]){
          const amount=prior?s[g]?.v:value(g)
          if(!filled(amount))continue
          const i=resolve(prior?s[a]?.v:value(a))
          if(!i){
            if(!prior&&amount!==0)unknown.push(a)
            continue
          }
          if(!Number.isSafeInteger(amount)||s[a]?.f||s[a]?.F||s[g]?.F||s[g]?.f&&!cleared.has(g)){
            unsafe=true;break
          }
          if(changed)touched.add(i)
          const sums=prior?before:after
          sums.set(i,(sums.get(i)||0)+amount)
        }
      }
      if(unknown.length)result.issues.push(title+' 계정을 확인하세요. '+unknown.slice(0,6).join(', ')+' 행은 계정별 합계에서 제외했습니다.')
      if(unsafe){
        result.issues.push(title+' 명세에 수식이나 숫자가 아닌 금액이 있어 계정별 합계를 유지했습니다.')
        continue
      }
      const patch=[]
      for(const i of touched){
        const cell=rows.get(i)[side],addr=cell.addr,raw=after.get(i)??'',prev=before.get(i)||0
        const v=value(addr),entry=changes.get(addr),original=s[addr]
        if(v===raw||!filled(v)&&raw==='')continue
        if(cell.locked||original?.f||original?.F||['e','b'].includes(original?.t)||ctx.legacy&&!original||
          s['!rows']?.[i-1]?.hidden||s['!cols']?.[side==='E'?4:5]?.hidden||
          entry&&entry.source!=='이전 자료 비움'||raw!==''&&!Number.isSafeInteger(raw)||
          !copyTo&&(filled(v)?v:0)!==prev){
          result.issues.push(addr+'의 기존 값이나 직접 입력을 유지했습니다. '+title+' 명세와 대조하세요.')
          unsafe=true;break
        }
        patch.push({sheet,addr,raw,source:'자동 합계'})
      }
      if(!unsafe)result.edits.push(...patch)
    }
    return result
  }
  self.FormDrivers.ledger=ctx=>driver(ctx,false)
  self.FormDrivers.ledger.accounts=accountEdits
  self.FormDrivers.ledger.monthSource=monthSource
  self.FormDrivers.report=ctx=>driver(ctx,true)
})()
