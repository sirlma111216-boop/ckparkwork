// A hospital deposits sheet and its monthly expense sheet share one workbook.
// Match the period printed in the form, never the active sheet or today's date.
;(()=>{
  'use strict'
  const clean=v=>String(v??'').normalize('NFKC').replace(/\s+/g,'')
  const empty=v=>v===undefined||v===null||v===''
  const same=(a,b)=>a===b||empty(a)&&empty(b)
  const amount=n=>Number.isFinite(n)&&Math.abs(n)<=Number.MAX_SAFE_INTEGER
  const numeric=v=>amount(v)?v:typeof v==='string'&&/^[+-]?\d[\d,]*(?:\.\d+)?$/.test(v.trim())?Number(v.replaceAll(',','')):null
  const match=(v,n)=>amount(n)&&numeric(v)===n
  const period=v=>{
    const p=clean(v).match(/(?:^|\D)((?:19|20|21)\d\d)[년./-](1[012]|0?[1-9])(?!\d)/)
    return p?p[1]+'-'+p[2].padStart(2,'0'):''
  }
  function dateIs(v,day,n){
    const t=clean(v)
    if(/^\d{5,7}(?:\.\d+)?$/.test(t))return Math.floor(Number(t))===n
    const d=t.match(/^(\d{4})[년./-]?(\d\d?)[월./-]?(\d\d?)(?:일|$|T|\.)/)
    return d&&d.slice(1).map(v=>v.padStart(2,'0')).join('-')===day
  }
  // Only cells in a known block may be written. Merged followers and formula
  // cells are never candidates, even when their displayed value is blank.
  function locked(s,a){
    const cell=s[a],col=a.charCodeAt(0)-65,row=Number(a.slice(1))-1
    return !!(s['!protect']||cell?.f||cell?.F||cell?.t==='e'||s['!merges']?.some(({s,e})=>
      col>=s.c&&col<=e.c&&row>=s.r&&row<=e.r&&(col!==s.c||row!==s.r)))
  }
  const otherColumns=[
    ['B',/건강보험/,/^(?:국민)?건강보험(?:수입|료)?$|^국민건강(?:가지급|초심|재심)$/],
    ['C',/의료급여|건생비/,/^(?:의료급여|건생비|의료급여건생비)(?:수입|초심|재심)?$/],
    ['D',/보훈/,/^보훈(?:국비|감면|수입|청구)?$/],
    ['E',/장애/,/^장애(?:인)?(?:의료비|지원금|수입)?$/],
    ['F',/자보|자동차보험/,/^(?:자보|자동차보험)(?:수입|진료비)?$/],
    ['G',/산재/,/^산재(?:진료비?|외래|수입|후유진료)?$/]
  ]
  // Reconstruct a missing day from the saved ledger. A verified daily sum
  // allows recognized groups to be recovered while other lines stay pending.
  function recoverOther(s,base,source,income,issues){
    const rows=(source.receipts||[]).filter(r=>['other','unknown'].includes(r.type)&&r.amount!=null)
    const total=source.income.other
    if(!rows.length&&total===null)return
    if(!amount(total)||rows.some(r=>!amount(r.amount))||rows.reduce((n,r)=>n+r.amount,0)!==total){
      issues.push('기타 수입의 명세 합계가 일치하지 않아 해당 항목을 복구하지 않았습니다.')
      return
    }
    const h=a=>clean(s[a]?.v),groups=new Map(),pending=[]
    for(const row of rows){
      const category=clean(row.category),memo=clean(row.memo)
      let col='',caption='',offset=0
      if(row.type==='other'){
        if(category==='보건소'&&memo==='백신접종비'){
          col='I';caption=memo;offset=1
        }else if(['국민건강','건강보험'].includes(category)&&memo==='의사소견서'){
          col='I';caption=memo
        }else if(['결산이자','예금이자'].includes(category)&&!memo){
          col='P';caption=category
        }else if(category==='보호건생비'&&memo==='의료급여건생비'&&/의료급여|건생비/.test(h('C5'))){
          col='C'
        }else if(category==='DB손해보험'&&row.id==='G98'&&clean(row.account)==='하나2'&&!memo&&!clean(row.note)&&/^(자보|자동차보험)$/.test(h('F5'))){
          // This exact payer and account on the same form were booked as
          // automobile insurance. Do not classify arbitrary insurers this way.
          col='F'
        }else col=otherColumns.find(([c,header,pattern])=>header.test(h(c+'5'))&&pattern.test(category))?.[0]
      }
      if(!col){pending.push(/^G\d+$/.test(row.id)?row.id:'행 미상');continue}
      const key=col+caption,group=groups.get(key)||{col,caption,offset,sum:0}
      group.sum+=row.amount
      groups.set(key,group)
    }
    if(pending.length)issues.push('기타 수입 '+pending.join(', ')+'의 계정 구분을 확인하세요. 해당 금액은 복구에서 제외했습니다.')
    const used=new Set()
    for(const {col,caption,offset,sum} of groups.values()){
      if(!caption){
        income('other-'+col,'기타 수입 '+col,col+base,sum)
        continue
      }
      const title=col==='I'?'H':'O'
      const known=col==='I'?h('H5')==='본인부담금'&&h('H6')==='의료기타':h('O5')==='일반'
      const slots=[base+offset,base+1-offset],labeled=slots.filter(i=>h(title+i)===caption)
      // Never move or duplicate an existing caption. An amount without a
      // caption could already represent this same group.
      const slot=labeled.length?labeled[0]:slots.find(i=>!used.has(col+i)&&empty(s[title+i]?.v)&&empty(s[col+i]?.v))
      if(!known||h(title+'7')!=='내역'||h(col+'7')!=='금액'||!slot||labeled.length>1||
        slots.some(i=>!h(title+i)&&!empty(s[col+i]?.v))){
        issues.push(caption+' 내역과 금액을 넣을 빈 칸을 확인하세요.')
        continue
      }
      used.add(col+slot)
      income('other-'+col+slot,caption,col+slot,sum,caption,title)
    }
  }
  function plan({wb,day,source,previous,recovery}){
    // Recovery is insert-only, even if an earlier sync record was supplied.
    const old=recovery===true?{}:previous?.records||{},records={...old},issues=[],notes=[],edits=[]
    let matched=0,sheet=''
    const stop=msg=>({valid:false,sheet,edits:[],records:{...old},issues:[msg],notes:[],matched:0})
    if(!source||!wb?.SheetNames?.length||!/^\d{4}-\d\d-\d\d$/.test(day)||!Number.isFinite(Date.parse(day))||
      new Date(day).toISOString().slice(0,10)!==day||source.day&&source.day!==day)return stop('경리일보와 수입지출내역의 일자를 확인하세요.')
    const ym=day.slice(0,7),serial=Math.floor(Date.parse(day)/86400000)+25569-(wb.Workbook?.WBProps?.date1904?1462:0)
    const prefix=day+':',inc=prefix+'income:',exp=prefix+'expense:'
    const incomeSheets=[],expenseSheets=[]
    for(const [index,name] of wb.SheetNames.entries()){
      const s=wb.Sheets[name]
      if(!s)continue
      const title=clean(s.A1?.v),h=a=>clean(s[a]?.v)
      const income=h('A5')==='입금일'&&h('J7')==='내역'&&h('K7')==='금액'&&/양방/.test(h('J6'))&&/카드/.test(h('M6'))&&/간병/.test(h('N5'))
      const expense=['지출일','거래처','내역','금액','계정과목'].every((t,i)=>h('BCDEF'[i]+'4')===t)
      if(!income&&!expense)continue
      if(/상가|아키디[컬칼]/.test(title))continue
      const dates=[period(name),period(h('A2')),period(title)].filter(Boolean)
      if(!dates.length||!dates.includes(ym))continue
      if(dates.some(v=>v!==ym))return stop('시트명과 표제의 귀속월이 다릅니다. 월간 장부를 확인하세요.')
      if(wb.Workbook?.Sheets?.[index]?.Hidden||s['!protect'])return stop('숨김 또는 보호된 월간 장부에는 자동 반영할 수 없습니다.')
      if(income)incomeSheets.push(name)
      if(expense)expenseSheets.push(name)
    }
    if(incomeSheets.length!==1||expenseSheets.length!==1||incomeSheets[0]===expenseSheets[0])
      return stop('해당 월의 수입·지출 시트를 하나씩 찾을 수 없습니다. 표제의 연월과 열 구성을 확인하세요.')
    const incomeSheet=incomeSheets[0],expenseSheet=expenseSheets[0],s=wb.Sheets[incomeSheet],e=wb.Sheets[expenseSheet]
    sheet=incomeSheet
    const days=Object.keys(s).filter(a=>/^A\d+$/.test(a)&&+a.slice(1)>=8&&dateIs(s[a].v,day,serial))
    if(days.length!==1)return stop('수입 시트에서 입금일이 일치하는 행을 하나만 찾을 수 있어야 합니다. 날짜를 확인하세요.')
    const base=+days[0].slice(1)
    if(!empty(s['A'+(base+1)]?.v))return stop('수입 시트의 하루 두 행 구조를 확인하세요.')
    const ranges=[]
    for(const a of Object.keys(e)){
      if(!/^E\d+$/.test(a))continue
      const sum=clean(e[a]?.f).replace(/\$/g,'').match(/^SUM\(E5:E(\d+)\)$/i)
      if(sum&&+sum[1]+1===+a.slice(1)&&+sum[1]>=5&&+sum[1]<=10000)ranges.push(+sum[1])
    }
    if(ranges.length!==1)return stop('지출 시트의 금액 합계 범위를 확인할 수 없어 반영을 보류했습니다.')
    const last=ranges[0]
    const put=(name,addr,raw)=>{
      if(!same(wb.Sheets[name][addr]?.v,raw))edits.push({sheet:name,addr,raw})
    }
    const unchanged=(r,name,allowed)=>r?.sheet===name&&r.values&&Object.keys(r.values).length>0&&
      Object.entries(r.values).every(([a,v])=>allowed.includes(a)&&!locked(wb.Sheets[name],a)&&same(wb.Sheets[name][a]?.v,v))
    const held=new Set(source.holdTypes||[])
    if(held.size)notes.push('미확인 수입은 이전 입력을 유지합니다.')
    function income(key,label,addr,n,caption,titleCol='J'){
      const k=inc+key,r=old[k]
      if(n===null&&!r)return
      if(n!==null&&!amount(n)){issues.push(label+' 금액을 확인하세요.');return}
      const title=caption?titleCol+addr.slice(1):'',fields=caption?[addr,title]:[addr]
      if(r&&(!unchanged(r,incomeSheet,fields)||!Object.hasOwn(r.values,addr))){
        issues.push(label+'의 이전 자동 입력이 변경되었습니다. 수기 내역을 유지합니다.');return
      }
      if(!r&&!empty(s[addr]?.v)){
        if(match(s[addr].v,n))matched++
        else issues.push(label+' '+addr+'의 기존 금액과 다릅니다. 기존 값을 유지합니다.')
        return
      }
      if(locked(s,addr)||caption&&(!empty(s[title]?.v)&&clean(s[title].v)!==clean(caption)||locked(s,title))){
        issues.push(label+' '+addr+'의 수식 또는 기존 내역을 확인하세요.');return
      }
      const values={[addr]:n??''}
      if(caption&&(empty(s[title]?.v)||r&&Object.hasOwn(r.values,title)))values[title]=n===null?'':caption
      for(const [a,v] of Object.entries(values))put(incomeSheet,a,v)
      if(n===null)delete records[k]
      else records[k]={sheet:incomeSheet,values}
      matched++
    }
    for(const [key,label,a,caption] of [
      ['cash','병원비 현금','K'+base,'병원비 현금수입'],['bank','병원비 계좌','K'+(base+1),'병원비 계좌수입'],
      ['card','카드수입','M'+base],['care','간병비','N'+base]
    ]){
      if(held.has(key)||!Object.hasOwn(source.income||{},key))continue
      income(key,label,a,source.income[key],caption)
    }
    const canUseOther=!held.has('other')&&Object.hasOwn(source.income||{},'other')
    if(canUseOther&&recovery===true)recoverOther(s,base,source,income,issues)
    else if(canUseOther){
      const sums=new Map()
      let unresolved=0,total=0
      const other=source.income.other
      for(const row of source.receipts||[]){
        if(!['other','unknown'].includes(row.type)||row.amount==null)continue
        if(!amount(row.amount)){unresolved++;continue}
        total+=row.amount
        const col=otherColumns.find(([col,header,pattern])=>header.test(clean(s[col+'5']?.v))&&pattern.test(clean(row.category)))?.[0]
        if(col)sums.set(col,(sums.get(col)||0)+row.amount)
        else unresolved++
      }
      if(unresolved||other!==null&&total!==other||other===null&&sums.size){
        issues.push('기타 수입의 계정 구분 또는 합계가 불확실해 기존 입력을 유지했습니다. 건강보험·의료급여 등 항목을 확인하세요.')
      }else for(const [col] of otherColumns)income('other-'+col,'기타 수입 '+col,col+base,sums.get(col)??null)
    }
    const finish=()=>({valid:true,sheet,edits,records,issues,notes,matched})
    if(source.holdExpenses||!Array.isArray(source.expenses)){
      notes.push('경리일보의 지출 명세를 확인하기 전까지 지출을 유지합니다.');return finish()
    }
    const next=new Map(),ids=new Set()
    for(const x of source.expenses){
      if(!x||typeof x.id!=='string'||!/^[\w.-]{1,120}$/.test(x.id)||ids.has(x.id)||x.amount!==null&&!amount(x.amount)){
        issues.push('지출 행 번호 또는 금액을 확인할 수 없어 지출은 변경하지 않았습니다.');return finish()
      }
      ids.add(x.id)
      if(x.amount===null)continue
      const line={C:String(x.payee??'').trim(),D:String(x.memo??'').trim(),E:x.amount,F:String(x.category??'').trim()}
      if([line.C,line.D,line.F].some(t=>t.length>32767)||!(line.C||line.D||line.F)){
        issues.push('지출에 거래처·내역·계정과목이 없거나 너무 깁니다. 지출은 유지합니다.');return finish()
      }
      next.set(x.id,line)
    }
    const owned=new Map(),reserved=new Set()
    const at=(col,i)=>e[col+i]?.v
    const today=i=>dateIs(at('B',i),day,serial)
    for(const [key,r] of Object.entries(old)){
      if(!key.startsWith(exp))continue
      const a=Object.keys(r?.values||{}).find(a=>/^E\d+$/.test(a))
      const i=a?+a.slice(1):0
      const ok=i>=5&&i<=last&&!reserved.has(i)&&today(i)&&
        unchanged(r,expenseSheet,[...'BCDEF'].map(c=>c+i))&&[...'CDEF'].every(c=>Object.hasOwn(r.values,c+i))
      if(!ok){
        issues.push('지출의 이전 자동 입력이 바뀌었거나 행 위치가 변경됐습니다. 중복 방지를 위해 지출은 유지합니다.');return finish()
      }
      owned.set(key.slice(exp.length),i)
      reserved.add(i)
    }
    const manual=[],slots=[],blank=[]
    for(let i=5;i<=last;i++){
      if(reserved.has(i))continue
      if(today(i)&&[...'CDEFG'].some(c=>!empty(at(c,i))))manual.push(i)
      else if([...'CDEFG'].every(c=>empty(at(c,i))&&!locked(e,c+i))&&!locked(e,'B'+i)){
        if(today(i))slots.push(i)
        else if(empty(at('B',i)))blank.push(i)
      }
    }
    const changes=new Map(),set=(addr,value)=>changes.set(addr,value)
    for(const [id,i] of owned){
      if(next.has(id))continue
      const fields=old[exp+id].values
      if(!empty(at('G',i))){issues.push('지출 '+i+'행의 추가 메모를 확인하세요. 이 행을 지우지 않았습니다.');continue}
      for(const a of Object.keys(fields))set(a,'')
      delete records[exp+id]
      if(Object.hasOwn(fields,'B'+i))blank.push(i)
      else slots.push(i)
      matched++
    }
    const pending=[],used=new Set()
    const duplicate=(i,line)=>match(at('E',i),line.E)&&['C','D','F'].some(c=>line[c]&&clean(at(c,i))===clean(line[c]))
    const write=(i,id,line)=>{
      const values={}
      if(empty(at('B',i))||changes.has('B'+i)||Object.hasOwn(old[exp+id]?.values||{},'B'+i))values['B'+i]=serial
      for(const [c,v] of Object.entries(line))values[c+i]=v
      for(const [a,v] of Object.entries(values))set(a,v)
      records[exp+id]={sheet:expenseSheet,values}
      matched++
    }
    for(const [id,line] of next){
      const current=owned.get(id),external=manual.find(i=>!used.has(i)&&duplicate(i,line))
      if(current){
        if(external)issues.push('지출 '+current+'행과 같은 수기 내역이 있어 기존 자동 입력을 유지합니다.')
        else write(current,id,line)
      }else if(external){used.add(external);matched++}
      else pending.push([id,line])
    }
    const leftover=manual.filter(i=>!used.has(i))
    const combined=leftover.length&&pending.length&&leftover.every(i=>numeric(at('E',i))!==null)&&
      leftover.reduce((n,i)=>n+numeric(at('E',i)),0)===pending.reduce((n,[,v])=>n+v.E,0)
    if(combined)issues.push('남은 경리일보 지출과 수기 합계가 같아 추가하지 않았습니다. 합산 내역을 확인하세요.')
    else for(const [id,line] of pending){
      if(leftover.some(i=>match(at('E',i),line.E)||['C','D'].some(c=>line[c]&&clean(at(c,i))===clean(line[c])))){
        issues.push('경리일보 '+id+'와 겹치는 수기 지출을 확인하세요. 중복을 피하려고 추가하지 않았습니다.');continue
      }
      const i=slots.shift()||blank.shift()
      if(!i){issues.push('지출 합계 수식 범위 안에 빈 행이 부족합니다. Excel에서 행과 합계 수식을 확인하세요.');break}
      write(i,id,line)
    }
    for(const [a,v] of changes)put(expenseSheet,a,v)
    return finish()
  }
  self.FlowMonthly={plan}
})()
