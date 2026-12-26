// Local settlement previews. Never copy account or identity fields into the editor.
;(()=>{
  'use strict'
  const clean = v => String(v ?? '').trim()
  const key = v => clean(v).replace(/\s/g,'').normalize('NFKC')
  const money = v => {
    const s=clean(v).replace(/[,\s원]/g,'')
    if(!s)return null
    if(s==='-')return 0
    return /^[-+]?\d+(\.\d+)?$/.test(s) && Number.isFinite(+s) ? +s : null
  }
  const fmt = x => x==null?'—':(+x.toFixed(3)).toLocaleString('ko-KR')
  const sum = list => list.reduce((s,x)=>s+(x??0),0)
  const col = i => XLSX.utils.encode_col(i)
  const end = s => Math.min(5000,Number(s?.['!ref']?.match(/(\d+)$/)?.[1])||0)
  const val = (s,c,r) => s?.[c+r]?.v
  const count = (n,u='건') => `${fmt(n)}${u}`
  const range = (start,last) => Array.from({length:Math.max(0,last-start+1)},(_,i)=>start+i)
  const mask = name => name ? name[0]+'*'+(name.length>2?name.slice(-1):'') : '이름 누락'
  const add = (m,k,x) => {
    if(!k)return
    if(!m.has(k))m.set(k,[])
    m.get(k).push(x)
  }
  const row = (s,r,n=20) => range(0,n-1).map(i=>key(s[col(i)+r]?.v))
  function findHeader(s,match){
    for(let i=1;i<=Math.min(end(s),16);i++)if(match(row(s,i)))return i
    return 0
  }
  function result(sheet){return {sheet,stats:[],notes:[],issues:[],sections:[]}}
  function choose(ctx,test){
    const {wb,sheet}=ctx
    return sheet || wb.SheetNames.find(n=>test(wb.Sheets[n])) || wb.SheetNames[0]
  }
  function careKind(s){
    if(findHeader(s,h=>h[1]==='성명'&&h[4]==='산정액'&&h[5].includes('원천징수')))return 'filing'
    if(findHeader(s,h=>h[1]==='성명'&&h[2].includes('근무일')&&h[6].includes('지급액')))return 'pay'
    if(findHeader(s,h=>h[2]==='성명'&&h[3]==='일당'&&h[5]==='사업소득'&&h[8]==='지급액'))return 'deduct'
    if(findHeader(s,h=>h[2]==='성명'&&h[3].includes('근무일')&&h[1].includes('간병료')))return 'calendar'
    const head=findHeader(s,h=>h[3]==='이름'&&h[4]==='간병료')
    if(head&&key(s['AK'+head]?.v)==='근무일수')return 'rota'
    return ''
  }
  function readDuties(wb){
    const map=new Map()
    for(const sheet of wb.SheetNames){
      const s=wb.Sheets[sheet]
      if(careKind(s)!=='calendar')continue
      for(let i=1;i<=end(s);i++){
        const name=key(val(s,'C',i)),days=money(val(s,'D',i))
        if(!name||name==='성명'||days==null)continue
        const marks=range(4,34).filter(j=>key(val(s,col(j),i))==='DN').length
        add(map,name,{sheet,i,days,rate:money(val(s,'B',i)),marks})
      }
    }
    return map
  }
  function roomCounts(ctx,out){
    for(const book of ctx.sources.careWork||[]){
      const sname=book.SheetNames.find(n=>{
        const m=key(n).match(/^(\d{2,4})[년./-](\d{1,2})월?$/)
        return m&&m[1].slice(-2)===ctx.ym.slice(2,4)&&+m[2]===+ctx.ym.slice(-2)
      })
      if(!sname){out.issues.push('간병근무현황에 해당 월 시트가 없습니다. 대상월을 다시 확인하세요.');continue}
      const s=book.Sheets[sname],rows=[]
      for(let i=3;i<=end(s);i++){
        if(key(s['B'+i]?.v)!=='환자수'||key(s['B'+(i+1)]?.v)!=='간병')continue
        const total=(r)=>sum(range(2,34).map(j=>money(s[col(j)+r]?.v)))
        const patients=total(i),care=total(i+1)
        if(!patients&&!care)continue
        const factor=s['AK'+i]?.f?.match(/^AJ\d+\/([0-9.]+)$/i)?.[1]
        rows.push([i+'~'+(i+1),fmt(patients),fmt(care),factor>0?fmt(patients/factor):'—'])
      }
      if(rows.length)out.sections.push({title:`병실별 근무현황 · ${sname}`,description:'근무현황 C~AI열의 일별 합계입니다. 환산은 원본 AK열에 있는 나눗셈을 적용합니다. 병실별 합계와 개인별 근무일수는 서로 다를 수 있습니다.',columns:['원본 행','환자수 합계','간병 합계','환산'],rows})
      else out.issues.push('선택한 근무현황에서 환자수와 간병 행을 확인할 수 없습니다.')
    }
  }
  function payForm(ctx,out,s){
    const sheet=out.sheet, work=readDuties(ctx.wb),rows=[],seen=new Set()
    let mismatches=0,invalid=0,duplicates=0,odd=0,gross=0,paid=0,links=0
    for(let i=1;i<=end(s);i++){
      const v=c=>ctx.value(sheet,c+i)
      if(s['F'+i]?.f!==`C${i}*D${i}`||s['G'+i]?.f!==`C${i}*E${i}`)continue
      const name=key(v('B')),days=money(v('C')),rate=money(v('D')),net=money(v('E'))
      const status=[], candidates=work.get(name)||[]
      const src=candidates.length===1?candidates[0]:null
      const id=key(v('H'))||name
      if(id&&seen.has(id)){status.push('동일인 반복');duplicates++}
      if(id)seen.add(id)
      if(!src)status.push(candidates.length?'동명 확인':'근무표 확인')
      else links++
      if(src&&src.days!==src.marks){odd++;status.push('DN 수 확인')}
      const suggest=src&&src.days===src.marks&&src.days!==days?src.days:undefined
      if(src&&src.days!==days){status.push('근무일 차이');mismatches++}
      if(src?.rate!=null&&src.rate!==net){status.push('공제 후 단가 차이');mismatches++}
      const bad=days==null||days<0||days>31||rate==null||net==null||net<0||net>rate
      if(bad){status.push('입력 확인');invalid++}
      if(!bad){gross+=days*rate;paid+=days*net}
      rows.push([`${i} · ${mask(name)}`,src?`${src.i}행 · ${fmt(src.days)}일 / DN ${src.marks}`:'—',
        ctx.cell(sheet,'C'+i,'number',suggest,src?`${src.sheet}!D${src.i} 근무일수`:''),
        ctx.cell(sheet,'D'+i,'number'),
        ctx.cell(sheet,'E'+i,'number',src?.rate!=null&&src.rate!==net&&src.rate<=rate?src.rate:undefined,src?`${src.sheet}!B${src.i} 공제 후 일당 후보`:''),
        bad?'—':fmt(days*rate),bad?'—':fmt(days*(rate-net)),bad?'—':fmt(days*net),status.join(' · ')||'일치'])
    }
    out.stats=[['근무표 연결',links,'건'],['신고액',fmt(gross),'원'],['공제액',fmt(gross-paid),'원'],['차인지급액',fmt(paid),'원']]
    if(rows.length!==links)out.issues.push(`근무현황에서 한 명으로 특정할 수 없는 ${count(rows.length-links)}은 수동으로 확인하세요.`)
    if(odd)out.issues.push(`근무일수와 DN 표기 개수가 다른 ${count(odd)}은 자동으로 일수를 제안하지 않습니다.`)
    if(mismatches)out.issues.push(`근무현황과 차이가 나는 항목 ${count(mismatches)}을 확인하세요.`)
    if(invalid)out.issues.push(`일수나 단가 등 입력이 유효하지 않은 ${count(invalid)}은 미리보기 합계에서 제외했습니다.`)
    if(duplicates)out.issues.push(`동일인 반복 ${count(duplicates)}이 있습니다. 병실 변경과 중복 지급 여부를 확인하세요.`)
    out.notes.push('신고액은 근무일수 × 일당, 지급액은 근무일수 × 공제 후 일당입니다. 지급내역서 F·G열의 수식과 개인정보 칸은 보존합니다.')
    out.sections.push({title:'간병료 지급 검산',description:'같은 파일의 근무현황에서 성명이 하나로 일치하면 D열 근무일수와 B열 공제 후 단가 후보를 비교합니다. 원본 소계와 별도 조정 행은 합산하지 않습니다.',columns:['행 · 성명','근무표 · 일수','근무일','일당','공제 후 일당','신고액','공제액','지급액','검토'],rows})
    const adjustments=[]
    for(let i=3;i<=end(s);i++){
      const addr='G'+i,c=s[addr],label=key(s['A'+i]?.v)
      if(c?.t!=='n'||c.f||!label)continue
      const isTotal=/총|합계|지급액/.test(label)
      const amount=money(ctx.value(sheet,addr))
      adjustments.push([addr,isTotal?'수기 합계':'별도 조정',ctx.cell(sheet,addr,'number'),isTotal&&amount!=null?fmt(amount-paid):'—'])
      if(isTotal&&amount!==paid)out.issues.push(`${addr} 수기 합계가 지급 계산액과 다릅니다. 별도 조정액을 확인하고 금액을 직접 수정하세요.`)
    }
    if(adjustments.length)out.sections.push({title:'수기 합계·조정액',description:'수식이 없는 칸은 근무일이나 단가를 바꿔도 자동으로 달라지지 않습니다. 차이는 수기 금액에서 차인지급액 합계를 뺀 값입니다.',columns:['셀','분류','기입 금액','차이'],rows:adjustments})
  }

  function deductionForm(ctx,out,s){
    const sheet=out.sheet,rows=[]
    let total=0,tax=0,odd=0
    for(let i=5;i<=end(s);i++){
      const v=c=>ctx.value(sheet,c+i)
      if(!s['I'+i]?.f?.includes(`F${i}-G${i}-H${i}`))continue
      const gross=money(v('F')),fees=money(v('G')),other=money(v('H'))
      const invalid=gross==null||gross<0||['G','H'].some(c=>clean(v(c))&&money(v(c))==null)
      const paid=invalid?null:gross-fees-other
      if(invalid||paid<0)odd++
      if(!invalid){total+=gross;tax+=fees+other}
      rows.push([`${i} · ${mask(key(v('C')))}`,fmt(money(v('E'))),fmt(gross),ctx.cell(sheet,'G'+i,'number'),
        ctx.cell(sheet,'H'+i,'number'),fmt(paid),invalid||paid<0?'금액 확인':'계산됨'])
    }
    out.stats=[['지급 대상',rows.length,'건'],['사업소득',fmt(total),'원'],['공제 합계',fmt(tax),'원'],['지급액',fmt(total-tax),'원']]
    if(odd)out.issues.push(`사업소득과 공제 금액을 확인할 항목이 ${count(odd)} 있습니다.`)
    out.sections.push({title:'원천내역 · 공제와 지급액',description:'근무표와 연결된 F열에서 두 공제 칸을 차감합니다. 빈 공제 칸은 0원으로 봅니다. 근무표를 변경한 사본은 Excel에서 계산·저장한 뒤 다시 확인하세요.',columns:['행 · 성명','근무일','사업소득','공제 G','공제 H','지급액','검토'],rows})
  }
  function rotaForm(ctx,out,s,calendar){
    const sheet=out.sheet,rows=[]
    let total=0,fees=0,review=0
    for(let i=calendar?3:5;i<=end(s);i++){
      const v=c=>ctx.value(sheet,c+i)
      const name=key(v(calendar?'C':'D'))
      if(!name||name==='성명'||name==='이름')continue
      const mark=range(calendar?4:5,calendar?34:35).map(c=>v(col(c)))
      if(!calendar&&!s['AK'+i]?.f?.startsWith('SUM(F'))continue
      if(calendar&&money(v('D'))==null&&!mark.some(x=>key(x)==='DN'))continue
      const qty=calendar?mark.filter(x=>key(x)==='DN').length:sum(mark.map(money))
      const recorded=money(v(calendar?'D':'AK')),unit=money(v(calendar?'B':'E')),extra=calendar?0:money(v('AM'))
      const days=calendar?recorded:qty
      total+=days??0
      if(recorded!==qty)review++
      const amount=unit!=null&&days!=null?unit*days+extra:null
      fees+=amount??0
      rows.push([`${i} · ${mask(name)}`,fmt(qty),calendar?ctx.cell(sheet,'D'+i,'number',qty&&qty!==recorded?qty:undefined,'이 행의 DN 표기 수'):fmt(recorded),
        ctx.cell(sheet,(calendar?'B':'E')+i,'number'),calendar?'—':ctx.cell(sheet,'AM'+i,'number'),fmt(amount),recorded!==qty?'일수 확인':'일치'])
    }
    out.stats=[['근무행',rows.length,'건'],['근무일수',fmt(total),'일'],['일당 기입분',fmt(fees),'원'],['일수 차이',review,'건']]
    out.notes.push('단가가 없는 행은 금액 합계에서 제외합니다. 휴무·교대·부분 근무가 있는 날은 직접 확인하세요.')
    if(!calendar){
      const footer=range(5,end(s)).find(i=>s['AK'+i]?.f?.includes('SUM(AK'))
      if(footer&&money(ctx.value(sheet,'AK'+footer))!==total)out.issues.push(`근무표 AK${footer}의 저장 합계와 세부 근무일수 합계가 다릅니다. 소계 수식 범위를 확인하세요.`)
    }
    out.sections.push({title:'개인 근무표 검산',description:calendar?'일별 DN 표기 수와 근무일수를 비교합니다.':'일별 입력 수치를 더해 근무일수를 대조합니다. 사업소득은 근무일수 × 간병료에 추가금을 합한 금액입니다.',columns:['행 · 성명','일별 합산','근무일수','간병료','추가금','계산액','검토'],rows})
  }
  function filingForm(ctx,out,s){
    const types={pay:['B','H','G'],deduct:['C','N','F']}, sources=new Map(),rows=[]
    const identity=(name,no)=>{
      const digits=clean(no).replace(/\D/g,'')
      return key(name)&&digits.length===13?key(name)+'|'+digits:''
    }
    let files=0
    for(const wb of ctx.sources.carePay||[])for(const [sheet,ws] of Object.entries(wb.Sheets)){
      const t=types[careKind(ws)]
      if(!t)continue
      const period=row(ws,1).join(' ').match(/(20\d\d)년(\d{1,2})월/)
      if(period&&period[1]+'-'+period[2].padStart(2,'0')!==ctx.ym){
        out.issues.push('표제의 귀속월이 다른 지급내역서를 후보에서 제외했습니다.')
        continue
      }
      files++
      const [who,num,c]=t
      for(let i=3;i<=end(ws);i++){
        const id=identity(val(ws,who,i),val(ws,num,i)),amount=money(val(ws,c,i))
        if(id&&amount!=null&&amount>=0)add(sources,id,{amount,at:`참고 ${files} · ${sheet}!${c}${i}`})
      }
    }
    let matches=0, entered=0, amount=0,withheld=0,reports=0,skipped=0,conflicts=0
    const ids=new Map()
    for(let i=6;i<=end(s);i++)add(ids,identity(val(s,'B',i),val(s,'C',i)),i)
    for(let i=6;i<=end(s);i++){
      const v=c=>ctx.value(out.sheet,c+i)
      if(!key(v('B'))||money(v('A'))==null)continue
      const id=identity(v('B'),v('C')),refs=sources.get(id)||[]
      const src=refs.length===1&&ids.get(id)?.length===1?refs[0]:null
      const base=money(v('E')),blank=!clean(v('E'))
      const known=s['J'+i]?.f===`E${i}/0.967`&&s['F'+i]?.f===`ROUNDDOWN(J${i}*3%,-1)`&&s['G'+i]?.f===`ROUNDDOWN(F${i}*10%,-1)`&&s['H'+i]?.f===`F${i}+G${i}`&&s['I'+i]?.f===`E${i}+H${i}`
      const calc=base!=null&&base>=0&&known
      const part=calc?Math.floor(base/0.967*0.03/10)*10:null
      const tax=calc?part+Math.floor(part/100)*10:null
      if(base!=null){amount+=base;entered++}
      if(calc){withheld+=tax;reports+=base+tax}
      if(!known)skipped++
      if(src)matches++
      if(src&&base!=null&&base!==src.amount)conflicts++
      const status=!src?(refs.length?'중복 · 확인':'연결 없음'):blank?'입력 후보':base!==src.amount?'차이 확인':'일치'
      rows.push([`${i} · ${mask(key(v('B')))}`,src?src.at:'—',src?fmt(src.amount):'—',
        ctx.cell(out.sheet,'E'+i,'number',src&&blank?src.amount:undefined,src?.at),fmt(tax),calc?fmt(base+tax):'—',status])
    }
    out.stats=[['자료 연결',matches,'건'],['산정액',fmt(amount),'원'],['원천징수 합계',fmt(withheld),'원'],['신고액',fmt(reports),'원']]
    if(!files)out.issues.push('같은 귀속월의 간병 지급내역서를 참고자료로 선택하면 빈 산정액에 지급 후보를 표시합니다.')
    if(rows.length>entered)out.issues.push(`산정액 미입력 ${count(rows.length-entered)}의 대상자와 지급 자료를 확인하세요.`)
    if(conflicts)out.issues.push(`지급 후보액과 다른 산정액 ${count(conflicts)}은 덮어쓰지 않고 표시했습니다.`)
    if(skipped)out.issues.push(`기준 수식과 다른 ${count(skipped)}은 세액·신고액 합계에 포함하지 않았습니다.`)
    out.notes.push(`산정액 ${count(entered)} 입력 · ${count(rows.length-entered)} 미입력. 원본 E~J열 수식이 일치하는 행만 미리 계산합니다. 신고 전 최종 확인이 필요합니다.`)
    out.sections.push({title:'간병비 신고용 산정액',description:'성명과 식별번호가 각각 고유하게 함께 일치하는 행을 연결합니다. 지급내역서 G열 또는 원천내역 F열을 후보로 사용합니다. 수당·조정액 등이 다를 수 있어 실제 지급 기준을 확인하세요.',columns:['행 · 성명','참고 셀','지급 후보','산정액','원천징수','신고금액','검토'],rows})
  }
  function care(ctx){
    const sheet=choose(ctx,s=>['pay','deduct','filing'].includes(careKind(s))),out=result(sheet),s=ctx.wb.Sheets[sheet]
    const kind=careKind(s)
    if(kind==='pay')payForm(ctx,out,s)
    else if(kind==='filing')filingForm(ctx,out,s)
    else if(kind==='deduct')deductionForm(ctx,out,s)
    else if(kind==='calendar'||kind==='rota')rotaForm(ctx,out,s,kind==='calendar')
    if(!out.sections[0]?.rows.length)out.issues.push('간병료 지급내역서, 원천내역, 개인 근무표 또는 신고용 간병비정산 시트를 선택하세요.')
    roomCounts(ctx,out)
    return out
  }

  const fieldNames={
    card:/^카드번호$/,day:/^(이용|승인|사용|매출|거래)일(자|시)?$/,amount:/^(청구|이용|사용|승인|매출|결제)금액(원)?$/,
    payee:/^가맹점(명)?$/,category:/^계정과목$/,dept:/^(사용|이용)부서$/,detail:/^(사용|이용)내역$/,
    approval:/^승인(번호|코드)$/,proof:/^(영수증|증빙|증빙여부|증빙서류)$/,status:/^(취소여부|승인구분|거래구분)$/,
    month:/^청구(년월|연월|월)$/
  }
  function cardLayout(s){
    for(let i=1;i<=Math.min(end(s),15);i++){
      const h=row(s,i,30),m={i}
      for(const [k,re] of Object.entries(fieldNames)){
        const n=h.findIndex(v=>re.test(v))
        if(n>=0)m[k]=col(n)
      }
      if(m.day&&m.payee&&m.amount&&m.card)return m
    }
    return null
  }
  function civil(v,book){
    if(typeof v==='number'&&v>20000&&v<300000){
      const epoch=Date.UTC(1899,11,30)
      return new Date(epoch+(Math.floor(v)+(book.Workbook?.WBProps?.date1904?1462:0))*86400000).toISOString().slice(0,10)
    }
    const m=clean(v).match(/^(20\d\d)[.년/-]\s*(\d{1,2})[.월/-]\s*(\d{1,2})(?:일|\s|$)/)||clean(v).match(/^(20\d\d)(\d\d)(\d\d)$/)
    if(!m)return ''
    const d=new Date(Date.UTC(+m[1],+m[2]-1,+m[3]))
    return d.getUTCMonth()===+m[2]-1&&d.getUTCDate()===+m[3]?d.toISOString().slice(0,10):''
  }
  function cardRows(book,sheet,m,read){
    const s=book.Sheets[sheet],rows=[]
    for(let i=m.i+1;i<=end(s);i++){
      const v=k=>m[k]?read(m[k]+i):null, day=civil(v('day'),book)
      const amount=money(v('amount')),merchant=clean(v('payee')),last=clean(v('card')).replace(/\D/g,'')
      const id=last.length>=4?last:''
      if((!day&&!merchant&&!id)||/^(소계|합계|총계)$/.test(key(merchant)))continue
      const approval=key(v('approval')),detail=clean(v('detail')),dept=clean(v('dept')),category=clean(v('category'))
      const base=id&&day&&merchant?[id,day,key(merchant)].join('|'):''
      const same=base&&amount!=null?base+'|'+amount:''
      const cancel=amount<0||/취소|환불/.test([v('status'),detail,merchant].join(' '))
      const ym=key(v('month')).match(/^(20\d\d)[.\-/년]?(\d{1,2})월?$/)
      const proof=clean(v('proof'))
      rows.push({i,day,id,amount,merchant,approval,detail,dept,category,base,same,cancel,proof,
        billed:ym?`${ym[1]}-${ym[2].padStart(2,'0')}`:''})
    }
    return rows
  }
  function reportRefs(ctx){
    const candidates=new Map()
    for(const w of ctx.sources.report||[]){
      for(const [name,s] of Object.entries(w.Sheets)){
        const mm=key(name).match(/^(\d{1,2})[./월-](\d{1,2})일?$/)
        if(!mm)continue
        const year=+ctx.ym.slice(0,4)-(+ctx.ym.slice(5)===1&&+mm[1]===12?1:0)
        const day=civil(`${year}-${mm[1]}-${mm[2]}`,w)
        if(!day)continue
        for(let i=1;i<=end(s);i++){
          if(key(val(s,'B',i))!=='사용내역'||key(val(s,'D',i))!=='사용부서'||key(val(s,'E',i))!=='금액')continue
          for(let r=i+1;r<=end(s);r++){
            const text=clean(val(s,'B',r)),amount=money(val(s,'E',r))
            if(s['E'+r]?.f?.toUpperCase().includes('SUM(')||/^(소계|합계|총계)$/.test(key(text)))break
            if(amount!=null&&text)add(candidates,day+'|'+amount,{at:name+'!B'+r,dept:clean(val(s,'D',r)),detail:text})
          }
        }
      }
    }
    return candidates
  }
  function references(ctx,sheet){
    const bills=[],examples=new Map(),accounts=new Map()
    let excluded=0
    for(const wb of [ctx.wb,...(ctx.sources.card||[])]){
      for(const name of wb.SheetNames){
        if(wb===ctx.wb&&name===sheet)continue
        const s=wb.Sheets[name],m=cardLayout(s)
        if(!m)continue
        const list=cardRows(wb,name,m,a=>s[a]?.v)
        for(const r of list){
          if(m.category||m.detail){
            if(!r.cancel&&r.merchant&&r.category)add(accounts,key(r.merchant),{category:r.category,at:name+'!'+m.category+r.i})
            if(!r.cancel&&r.id&&r.merchant&&r.category&&r.dept&&r.detail)
              add(examples,r.id+'|'+key(r.merchant),{...r,at:name+'!'+m.amount+r.i})
          }else if(r.billed&&r.billed!==ctx.ym)excluded++
          else if(r.day&&r.id&&r.amount!=null)bills.push({...r,at:name+'!'+m.amount+r.i})
        }
      }
    }
    return {bills,examples,accounts,excluded}
  }
  function subtotalChecks(ctx,sheet,s,m,entries){
    const cells=new Map(entries.map(r=>[r.i,r.amount])),differences=[]
    for(let i=m.i+1;i<=end(s);i++){
      const a=m.amount+i,f=s[a]?.f?.replaceAll('$','').trim()
      if(!f)continue
      const block=f.match(new RegExp('^SUM\\('+m.amount+'(\\d+):'+m.amount+'(\\d+)\\)$','i'))
      if(!block||+block[2]>=i||+block[1]<1)continue
      const list=range(+block[1],+block[2]).map(n=>money(ctx.value(sheet,m.amount+n)))
      const amount=sum(list),cached=money(s[a].v)
      const recognized=sum(range(+block[1],+block[2]).map(n=>cells.get(n)))
      if(cached!==amount||recognized!==amount)
        differences.push([a,`${m.amount}${block[1]}~${m.amount}${block[2]}`,fmt(cached),fmt(amount),fmt(recognized)])
    }
    return differences
  }
  function card(ctx){
    const sheet=choose(ctx,s=>cardLayout(s)?.detail),out=result(sheet),s=ctx.wb.Sheets[sheet],m=cardLayout(s)
    if(!m){out.issues.push('카드번호·이용일자·청구금액·가맹점 열이 있는 시트를 선택하세요.');return out}
    const entries=cardRows(ctx.wb,sheet,m,a=>ctx.value(sheet,a)),rows=[]
    const {bills,examples,accounts,excluded}=references(ctx,sheet),reports=reportRefs(ctx)
    const refs=new Map(),bases=new Map(),duplicates=new Map(),dates=new Map(),positive=new Map()
    const keyOf=r=>r.approval?r.id+'|'+r.approval+'|'+Math.sign(r.amount):r.same
    const opposite=r=>r.id&&r.merchant&&r.amount?[r.id,key(r.merchant),Math.abs(r.amount)].join('|'):''
    for(const item of bills){add(refs,item.same,item);add(bases,item.base,item)}
    for(const r of entries){
      add(duplicates,keyOf(r),r)
      if(r.day)add(dates,r.day+'|'+r.amount,r)
      if(!r.cancel&&r.amount>0)add(positive,opposite(r),r)
    }
    let total=0,cancelled=0,dup=0,gaps=0,unclear=0,matched=0,unmatched=0
    const editable=['category','dept','detail','proof'].filter(k=>m[k])
    const groupTotals=new Map(),labels={category:'계정과목',dept:'사용부서',detail:'사용내역',proof:'증빙'}
    for(const r of entries){
      const status=[],candidates=refs.get(r.same)||[],bill=candidates.find(b=>!b.used)
      if(bill){bill.used=true;matched++}
      let amountHint
      if(!bill&&bills.length){
        unmatched++
        const alts=bases.get(r.base)||[]
        if(alts.length===1&&!alts[0].used&&alts[0].amount!==r.amount){
          status.push(`${alts[0].at} 금액 차이 ${r.amount==null?'':fmt(r.amount-alts[0].amount)}`)
          if(r.amount==null)amountHint=alts[0]
        }else status.push('청구 짝 미확인')
      }
      if(r.amount==null||!r.day||!r.id||!r.merchant){status.push('기본 정보 확인');unclear++}
      if(r.cancel){
        if(r.amount<0){
          cancelled+=-r.amount
          status.push(positive.get(opposite(r))?.length===1?'취소 원거래 후보 있음':'환불·취소 확인')
        }else status.push('취소 부호 확인')
      }
      if((duplicates.get(keyOf(r))||[]).length>1){dup++;status.push('중복 후보')}
      if(r.amount!=null){
        total+=r.amount
        const group=r.id?'끝 '+r.id.slice(-4):'카드 미확인'
        const sums=groupTotals.get(group)||[0,0,0]
        sums[0]++;sums[1]+=Math.max(0,r.amount);sums[2]+=Math.min(0,r.amount)
        groupTotals.set(group,sums)
      }
      const missing=editable.filter(k=>!r[k]||(k==='proof'&&/미첨부|없음|미제출/.test(r[k])))
      if(missing.length){gaps++;status.push(missing.map(k=>labels[k]).join('·')+' 확인')}
      const prior=examples.get(r.id+'|'+key(r.merchant))||[]
      const consensus=prior.length&&prior.every(p=>p.category===prior[0].category&&p.dept===prior[0].dept&&p.detail===prior[0].detail)?prior[0]:null
      const codes=accounts.get(key(r.merchant))||[]
      const account=codes.length&&codes.every(p=>p.category===codes[0].category)?codes[0]:null
      const byDay=r.day+'|'+r.amount, report=reports.get(byDay)||[]
      const entry=report.length===1&&dates.get(byDay)?.length===1?report[0]:null
      const conflict=entry&&r.dept&&key(entry.dept)!==key(r.dept)
      if(conflict)status.push('보고서 부서 확인')
      const hint=entry&&!conflict?entry:consensus
      const inputs=editable.map(k=>{
        const src=k==='category'?(consensus||account):hint
        const offer=!r.cancel&&!r[k]&&src?.[k]?src:null
        return ctx.cell(sheet,m[k]+r.i,'text',offer?offer[k]:undefined,offer?`${offer.at} ${offer===entry?'보고일·금액 단일 후보':offer===account?'가맹점별 단일 계정과목':'카드·가맹점 참고자료'}`:'')
      })
      const dateCell=ctx.cell(sheet,m.day+r.i,s[m.day+r.i]?.t==='n'?'date':'text')
      rows.push([`${r.i} · ${r.id?'••'+r.id.slice(-4):'—'}`,dateCell,ctx.cell(sheet,m.payee+r.i),
        ctx.cell(sheet,m.amount+r.i,'number',amountHint?.amount,amountHint?.at),...inputs,
        (bill?bill.at+' 일치 · ':'')+(status.join(' · ')||'기입됨')])
    }
    out.stats=[['거래',entries.length,'건'],['순청구액',fmt(total),'원'],['음수 차감',fmt(cancelled),'원'],['기입 확인',gaps,'건']]
    if(!entries.length)out.issues.push('사용 내역 행을 찾지 못했습니다. 대상 시트와 표 구조를 확인하세요.')
    if(excluded)out.notes.push(`청구년월이 다른 원장 행 ${count(excluded)}은 대조에서 제외했습니다. 이용일과 청구월은 다를 수 있습니다.`)
    if(!editable.length)out.notes.push('청구 원장입니다. 분류와 사용내역을 작성하려면 사용내역 양식 시트를 선택하세요.')
    if(unclear)out.issues.push(`날짜·금액·카드·가맹점을 확인할 행 ${count(unclear)}이 있습니다. 날짜가 없는 수수료·할인도 금액이 있으면 포함합니다.`)
    if(dup)out.issues.push(`중복 후보 ${count(dup)}은 지급 여부를 확인하세요. 승인번호가 없으면 카드·일자·가맹점·금액 기준이며 합계에서 제외하지 않았습니다.`)
    if(bills.length)out.notes.push(`청구 원장 ${count(bills.length)} 중 ${count(matched)} 일치 · 사용내역 ${count(unmatched)} 짝 미확인. 같은 거래도 원장 한 행당 한 번만 연결합니다.`)
    if(!bills.length&&editable.length)out.notes.push('참고자료에 청구 원장을 추가하면 카드번호·일자·가맹점·금액으로 비교합니다.')
    out.notes.push('순청구액은 기입된 금액의 부호대로 합산합니다. 공제·취소·중복 후보와 실제 증빙을 확인하세요. 보고서의 날짜·금액 단일 후보, 참고자료의 카드·가맹점별 공통 기입값과 가맹점별 단일 계정과목은 빈칸에만 제안합니다.')
    out.sections.push({title:'카드별 정산',description:'카드별 합계는 끝 4자리로 묶었습니다. 음수는 이미 순청구액에서 차감했습니다.',columns:['카드','건수','양수 금액','음수 금액','순청구액'],rows:[...groupTotals].map(([id,[n,p,m]])=>[id,n,fmt(p),fmt(m),fmt(p+m)])})
    out.sections.push({title:'법인카드 사용내역',description:'원본 행을 수정할 수 있습니다. 증빙 열이 없는 양식은 사용내역에 증빙 확인 여부를 함께 적으세요.',columns:['행 · 카드','이용일자','가맹점','청구금액',...editable.map(k=>labels[k]),'대조 · 점검'],rows})
    const diffs=subtotalChecks(ctx,sheet,s,m,entries)
    if(diffs.length)out.sections.push({title:'소계 확인',description:'금액 변경 후 Excel에서 다시 계산하면 저장된 소계가 달라질 수 있습니다.',columns:['소계 셀','산출 범위','원본 저장값','편집 후 계산','인식 거래 합'],rows:diffs})
    const others=bills.filter(b=>!b.used)
    if(others.length)out.sections.push({title:'청구 원장에서 짝을 찾지 못한 행',description:'청구월·매입일·취소·집계 범위가 다른지 확인하세요.',columns:['청구 원장','이용일','카드 끝자리','가맹점','청구액'],rows:others.map(b=>[b.at,b.day,b.id.slice(-4),b.merchant,fmt(b.amount)])})
    return out
  }
  self.FormDrivers.care=care
  self.FormDrivers.card=card
})()
