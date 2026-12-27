// Local, deterministic journal links. Never match by amount alone or
// interpret a computed result as a writable cell.
;(()=>{
  'use strict'
  const routes={
    cash:['receipt','report','monthly'],bank:['receipt','report','monthly','ledger'],
    receipt:['cash','bank','ledger','report','monthly'],
    ledger:['report','monthly'],monthly:['ledger','report','card'],
    report:['monthly','card'],card:['report','monthly'],
    expense:['monthly','ledger'],sales:['monthly','expense']
  }
  const clean=v=>String(v??'').normalize('NFKC').replace(/\s+/g,'')
  const blank=v=>!clean(v)
  const val=(ws,a)=>ws[a]?.v
  const txt=(ws,a)=>clean(val(ws,a))
  const money=v=>{
    if(blank(v)||clean(v)==='-')return 0
    const n=typeof v==='number'?v:/^[-+]?\d+(?:,\d{3})*(?:\.\d+)?원?$/.test(clean(v))?Number(clean(v).replace(/[,원]/g,'')):NaN
    return Number.isSafeInteger(n)?n:NaN
  }
  const same=(a,b)=>a===b||blank(a)&&blank(b)
  const end=s=>Math.min(50000,Number(s['!ref']?.match(/\d+$/)?.[0])||0)
  const names=wb=>wb.SheetNames.filter((n,i)=>!wb.Workbook?.Sheets?.[i]?.Hidden)
  const serial=(date,wb)=>Date.parse(date)/86400000+25569-(wb.Workbook?.WBProps?.date1904?1462:0)
  function dateOf(v,wb){
    if(/^\d{5}(?:\.\d+)?$/.test(clean(v)))return new Date((Math.floor(Number(v))-serial('1970-01-01',wb))*86400000).toISOString().slice(0,10)
    const m=String(v??'').trim().match(/^(\d{4})[년./-]?\s*(\d\d?)[월./-]?\s*(\d\d?)(?:$|일|T|\s|\.)/)
    const d=m&&m[1]+'-'+m[2].padStart(2,'0')+'-'+m[3].padStart(2,'0')
    return d&&Number.isFinite(Date.parse(d))&&new Date(d).toISOString().slice(0,10)===d?d:''
  }
  function accept(s,t){
    if(!routes[s.k]?.includes(t.k)||s.g!==t.g||!s.g)return false
    if(['bank','receipt','cash'].includes(t.k)){
      const year=String(t.name||t.path?.split(/[\\/]/).pop()||'').match(/(?:^|\D)(20\d\d)(?!\d)/)?.[1]
      if(t.k==='cash'&&year)return year===s.ym.slice(0,4)
      return t.ym===s.ym||/통장입금|병원비입금|계좌입금|입출금내역/.test(clean(t.name||t.path))
    }
    if(t.k==='card'&&/^\d{4}-\d\d$/.test(s.ym)){
      const next=new Date(Date.parse(s.ym+'-01')+32*86400000).toISOString().slice(0,7)
      return [s.ym,next].includes(t.ym)
    }
    return t.k==='monthly'&&t.flowMonths?.length&&!t.fixed?t.flowMonths.includes(s.ym):t.ym===s.ym
  }
  const isCard=s=>['카드번호','계정과목','사용부서','이용일자','청구금액','가맹점','사용내역'].every((x,i)=>txt(s,'BCDEFGH'[i]+'1')===x)
  const isExpenses=(s,r)=>['지출일','거래처','내역','금액','계정과목'].every((x,i)=>txt(s,'BCDEF'[i]+r)===x)
  const isReport=s=>/일일보고/.test(txt(s,'B2'))
  const isLedger=s=>txt(s,'E4')==='수입'&&txt(s,'F4')==='지출'
  const isMonth=s=>txt(s,'A5')==='입금일'&&txt(s,'J7')==='내역'&&txt(s,'K7')==='금액'&&/양방/.test(txt(s,'J6'))&&/카드/.test(txt(s,'M6'))&&/간병/.test(txt(s,'N5'))
  function period({source,changes,day,ym}){
    const months=new Set()
    for(const x of changes){
      const ws=source.wb.Sheets[x.sheet],r=Number(x.addr.match(/\d+$/)?.[0])
      if(!ws)continue
      const a=isCard(ws)?'E'+r:isExpenses(ws,4)||isExpenses(ws,3)?'B'+r:isReport(ws)?'E5':isLedger(ws)?'D3':'A'+r
      const date=dateOf(val(ws,a),source.wb)
      if(date)months.add(date.slice(0,7))
    }
    if(months.size===1)return [...months][0]
    return day?.slice(0,7)||ym
  }
  function table(sheet,ws,col,head,limit=400){
    for(let r=head+2;r<=Math.min(limit,end(ws));r++){
      const m=clean(ws[col+r]?.f).replace(/\$/g,'').toUpperCase().match(/^SUM\(([A-Z]+)(\d+):([A-Z]+)(\d+)\)$/)
      if(m&&m[1]===col&&m[3]===col&&+m[2]===head+1&&+m[4]<r&&+m[4]>=head+1)return {sheet,ws,first:head+1,last:+m[4],col}
    }
  }
  const rows=area=>area?Array.from({length:area.last-area.first+1},(_,i)=>area.first+i):[]
  function ledger(sheet,s,income){
    for(let i=1;i<Math.min(end(s),300);i++){
      if(!txt(s,'A'+i).endsWith(income?'수입내역':'지출내역')||txt(s,'A'+(i+1))!=='구분')continue
      const col=['G','F'].find(c=>txt(s,c+(i+1))==='금액')
      if(col)return table(sheet,s,col,i+1)
    }
  }
  function report(sheet,s,card=false){
    if(!isReport(s))return
    for(let i=1;i<Math.min(end(s),300);i++){
      if(card&&txt(s,'B'+i)==='사용내역'&&txt(s,'D'+i)==='사용부서'&&txt(s,'E'+i)==='금액')return table(sheet,s,'E',i)
      if(!card&&txt(s,'B'+i)==='구분'&&/^(내용|내역)$/.test(txt(s,'C'+i))&&txt(s,'B'+(i+1))==='수입')return table(sheet,s,'D',i)
    }
  }
  // Resolve only a direct cell mirror or a blank-on-zero mirror. Any
  // other formula remains read-only, including cached account totals.
  function mirror(s,a){
    const cell=s[a]
    if(!cell?.f)return cell?.F?'':a
    const f=clean(cell.f).replace(/\$/g,'').toUpperCase()
    const m=f.match(/^([A-Z]+\d+)$/)||f.match(/^IF\(([A-Z]+\d+)=0,"",\1\)$/)
    return m&&m[1].match(/\d+$/)[0]===a.match(/\d+$/)[0]?m[1]:''
  }
  const channels=new WeakMap()
  function accounts(doc){
    if(!channels.has(doc.wb))channels.set(doc.wb,ExcelMatch.extract(doc.wb,doc.k))
    return channels.get(doc.wb)
  }
  // A subtotal formula may already have its new cached value on disk.
  // Evaluate both states from the same field delta before comparing the row.
  const projections=new WeakMap()
  function projected(doc,previous,field,sheet,addr){
    if(!projections.has(previous))projections.set(previous,{})
    const memo=projections.get(previous)
    if(!memo[field])memo[field]=SheetCalc.create(doc.wb,{edits:[...previous.values()].map(e=>({...e,raw:e[field]}))})
    const value=memo[field](sheet,addr)
    return value.stale?NaN:value.value
  }
  function item(doc,row,previous,field='before'){
    const s=doc.wb.Sheets[row.sheet]
    const addr=row.cols.map(c=>mirror(s,c+row.row))
    const values=addr.map((a,i)=>{
      const source=a||row.cols[i]+row.row
      if(previous?.size&&s[source]?.f&&(row.cols.length===5?i===3:i===8||i===10))
        return projected(doc,previous,field,row.sheet,source)
      if(!a)return row.values[i]
      const p=previous?.get(row.sheet+'!'+a)
      return p?p[field]:val(s,a)
    })
    values[0]=dateOf(values[0],doc.wb)||row.date
    const cash=values.length===5,key=JSON.stringify(values.slice(0,cash?1:4).map(clean))
    const nums=values.map(money)
    const medical=cash?nums[1]+nums[2]:nums[4]+nums[5]+nums[6]+nums[7]
    const care=nums[cash?4:9]
    const valid=Number.isSafeInteger(medical)&&Number.isSafeInteger(care)&&medical===nums[cash?3:8]&&(cash||medical+care===nums[10])
    return {sheet:row.sheet,row:row.row,addr,values,key,nums,medical,care,valid}
  }
  // Some exported registers store subtotals as numbers. A single edit to
  // a component is sufficient for downstream totals if the previous row
  // reconciled exactly and the subtotal has not been manually overridden.
  function settlement(doc,row,previous){
    const after=item(doc,row,previous,'raw'),prior=item(doc,row,previous)
    const touched=after.addr.map((a,i)=>previous.has(row.sheet+'!'+a)?i:-1).filter(i=>i>=0)
    if(touched.some(i=>previous.get(row.sheet+'!'+after.addr[i])?.derived))after.derived=true
    const cash=after.values.length===5
    const parts=cash?[1,2]:[4,5,6,7,9]
    const totals=cash?[[3,after.medical]]:[[8,after.medical],[10,after.medical+after.care]]
    const direct=i=>after.addr[i]&&!doc.wb.Sheets[row.sheet][after.addr[i]]?.f
    if(!after.valid&&prior.valid&&after.key===prior.key){
      if(touched.some(i=>parts.includes(i))&&totals.every(([i,value])=>Number.isSafeInteger(value)&&
        (after.nums[i]===value||direct(i)&&!touched.includes(i)&&after.nums[i]===prior.nums[i]))){
        for(const [i,value] of totals)if(after.nums[i]!==value){
          after.nums[i]=after.values[i]=value
          touched.push(i)
        }
        after.valid=true
        after.derived=true
      }
    }
    if(after.valid&&prior.valid&&touched.some(i=>parts.includes(i))){
      for(const [i] of totals)if(!direct(i)&&after.nums[i]!==prior.nums[i]){
        touched.push(i)
        after.derived=true
      }
    }
    return {after,prior,touched}
  }
  // Rebuild each generation from the opening workbook and user edits.
  // Only replace existing numeric totals on a previously balanced row.
  // Never overwrite an explicit input, a protected cell or a formula.
  function subtotals(source,edits){
    if(!['bank','receipt','cash'].includes(source.k)||!edits.length)return []
    const {wb}=source,previous=new Map(),dirty=new Set(),out=[]
    for(const e of edits){
      const {sheet,addr}=e
      previous.set(sheet+'!'+addr,{...e,before:wb.Sheets[sheet]?.[addr]?.v??''})
      dirty.add(sheet+'!'+addr.match(/\d+$/)?.[0])
    }
    for(const [channel,list] of Object.entries(accounts(source))){
      const cash=channel==='cash'
      if(!['cash','kb','hana'].includes(channel)||list[0]?.cols.length!==(cash?5:11))continue
      for(const row of list){
        const {sheet}=row,ws=wb.Sheets[sheet]
        if(row.invalid||!dirty.has(sheet+'!'+row.row)||ws['!protect']||ws['!rows']?.[row.row-1]?.hidden||
          wb.Workbook?.Sheets?.[wb.SheetNames.indexOf(sheet)]?.Hidden)continue
        const {after,prior}=settlement(source,row,previous)
        if(!after.derived||!prior.valid||!after.valid)continue
        const totals=(cash?[3]:[8,10]).filter(i=>after.addr[i]&&!ws[after.addr[i]]?.f&&prior.nums[i]!==after.nums[i]&&!previous.has(sheet+'!'+after.addr[i]))
        const safe=totals.every(i=>{
          const addr=after.addr[i],cell=ws[addr]
          if(!addr||cell?.t!=='n'||!Number.isSafeInteger(cell.v)||cell.f||cell.F||after.addr.filter(a=>a===addr).length!==1)return false
          const {r,c}=XLSX.utils.decode_cell(addr)
          return !ws['!cols']?.[c]?.hidden&&!(ws['!merges']||[]).some(m=>m.s.r<=r&&r<=m.e.r&&m.s.c<=c&&c<=m.e.c&&(m.s.r!==r||m.s.c!==c))
        })
        if(safe)for(const i of totals)out.push({sheet,addr:after.addr[i],raw:after.nums[i],source:'자동 합계'})
      }
    }
    return out
  }
  function accountRows(ctx){
    const {source,target,previous,ym,put,issue}=ctx
    const src=accounts(source),dest=accounts(target)
    const sums=new Map()
    for(const [channel,list] of Object.entries(src)){
      const cash=channel==='cash',width=cash?5:11
      if(!['cash','kb','hana'].includes(channel)||list[0]?.cols.length!==width)continue
      const edited=list.filter(r=>ctx.dirty.has(r.sheet+'!'+r.row))
      for(const row of edited){
        const {after,prior,touched}=settlement(source,row,previous)
        if(!touched.length||!row.date.startsWith(ym)||after.key!==prior.key||row.invalid)continue
        if(!cash&&(!clean(after.values[1])||!clean(after.values[2])||!clean(after.values[3])))continue
        if(!after.valid){issue('수납 내역과 금액 합계가 달라 반영을 보류했습니다.');continue}
        if(dest[channel]?.[0]?.cols.length===width){
          if(after.derived&&target.k==='bank'){
            issue('수납 합계가 통장과 일치하는지 확인하세요. 통장 금액은 유지했습니다.')
            continue
          }
          const choices=dest[channel].filter(r=>r.date===row.date).map(r=>item(target,r)).filter(x=>x.key===after.key)
          const sameKey=list.filter(r=>r.date===row.date&&item(source,r).key===after.key)
          if(choices.length!==1||sameKey.length!==1){if(choices.length)issue('같은 날짜의 수납 건을 하나로 구분할 수 없습니다.');continue}
          const match=choices[0],s=target.wb.Sheets[match.sheet]
          const fields=Array.from({length:width-(cash?1:4)},(_,i)=>i+(cash?1:4))
          if(fields.some(i=>!touched.includes(i)&&match.nums[i]!==after.nums[i])){issue('수납표의 나머지 금액도 달라 별도 확인이 필요합니다.');continue}
          if(fields.some(i=>touched.includes(i)&&match.nums[i]!==after.nums[i]&&
              (!match.addr[i]||s[match.addr[i]]?.f||!blank(match.values[i])&&match.nums[i]!==prior.nums[i]))){
            issue('기존 입금 내역 또는 수식이 달라 해당 건을 유지했습니다.');continue
          }
          for(const i of fields)if(touched.includes(i)&&match.addr[i]&&!s[match.addr[i]]?.f)
            put(match.sheet,match.addr[i],blank(after.values[i])?'':after.nums[i],match.nums[i]===prior.nums[i]?match.values[i]:undefined,'수납 자료 대조')
        }
        if(!['ledger','report','monthly'].includes(target.k)||!touched.some(i=>i>=(cash?1:4)))continue
        const key=(cash?'cash':'bank')+row.date
        if(!sums.has(key))sums.set(key,{cash,date:row.date,changed:new Set()})
        for(const i of touched)sums.get(key).changed.add(channel+i)
      }
    }
    for(const {cash,date,changed} of sums.values()){
      const group=Object.entries(src).filter(([k])=>cash?k==='cash':k==='kb'||k==='hana')
      const records=group.flatMap(([channel,list])=>list.filter(r=>r.date===date).map(r=>{
        const {after:current,prior}=settlement(source,r,previous)
        return {channel,r,current,prior}
      }))
      if(!records.length||records.some(x=>x.r.invalid||!x.current.valid||!x.prior.valid))continue
      const total=k=>records.reduce((n,x)=>n+x[k].medical,0)
      if(total('current')!==total('prior')&&target.k!=='ledger')writeIncome(ctx,date,cash?'cash':'bank',total('current'),total('prior'))
      if(!cash&&target.k==='ledger'){
        for(const [channel] of group){
          const data=records.filter(o=>o.channel===channel)
          for(const [i,tag] of [[4,'외래정산'],[5,'중간정산'],[6,'중도금'],[7,'퇴원정산'],[9,'간병비']]){
            if(!changed.has(channel+i))continue
            const value=k=>data.reduce((n,o)=>n+o[k].nums[i],0)
            if(value('current')!==value('prior'))writeBank(ctx,date,channel,tag,value('current'),value('prior'))
          }
        }
      }
    }
  }
  function uniqueSheet(ctx,k,date){
    const doc=ctx.target
    const valid=names(doc.wb).filter(n=>{
      const s=doc.wb.Sheets[n]
      return dateOf(val(s,k==='ledger'?'D3':'E5'),doc.wb)===date&&(k==='ledger'?isLedger(s)||!!ledger(n,s,true):isReport(s))
    })
    if(valid.length>1)ctx.issue('같은 날짜의 일보가 두 개 이상입니다.')
    return valid.length===1?valid[0]:''
  }
  function writeBank(ctx,date,channel,tag,after,before){
    const n=uniqueSheet(ctx,'ledger',date)
    if(!n)return
    const s=ctx.target.wb.Sheets[n],area=ledger(n,s,true),bank=channel==='kb'?'국민':'하나'
    if(!area)return
    let account=''
    const options=rows(area).filter(r=>{
      account=txt(s,'A'+r)||account
      return account.startsWith(bank)&&txt(s,'B'+r).includes(tag)
    })
    const known=options.filter(r=>before&&money(val(s,area.col+r))===before)
    const r=known.length===1?known[0]:options.length===1?options[0]:0
    if(r)ctx.put(n,area.col+r,after,before,'계좌별 수납 명세')
    else if(options.length)ctx.issue('같은 정산 구분의 수입 명세가 여러 건입니다.')
  }
  const tags={bank:/^(병원비계좌수입|계좌병원비(수입)?|병원비계좌입금)$/,cash:/^(병원비현금수입|현금병원비(수입)?|병원비현금입금)$/,card:/^카드수입$/}
  const type=t=>Object.keys(tags).find(k=>tags[k].test(t))
  function writeIncome(ctx,date,kind,raw,expected){
    const {target,put,issue}=ctx
    if(target.k==='report'){
      const n=uniqueSheet(ctx,'report',date)
      if(!n)return
      const s=target.wb.Sheets[n],area=report(n,s)
      const matches=rows(area).filter(i=>type(txt(s,'C'+i))===kind)
      if(matches.length===1)put(n,'D'+matches[0],raw,expected,'일일보고 수입')
      else if(matches.length>1)issue('수입 항목이 일일보고서에 중복됩니다.')
    }else if(target.k==='monthly'){
      const options=[]
      for(const n of names(target.wb)){
        const s=target.wb.Sheets[n]
        if(!isMonth(s))continue
        for(let r=8;r<Math.min(end(s),120);r++)if(dateOf(val(s,'A'+r),target.wb)===date&&blank(val(s,'A'+(r+1)))){
          const i=r+(kind==='bank'?1:0)
          if(kind!=='card'&&txt(s,'J'+i)&&type(txt(s,'J'+i))!==kind)continue
          options.push([n,(kind==='card'?'M':'K')+i])
        }
      }
      if(options.length===1)put(...options[0],raw,expected,'입금일별 수입')
      else if(options.length>1)issue('월간 수입 장부의 같은 날짜가 중복됩니다.')
    }
  }
  function monthEntries(ctx,sheet,s,changes){
    if(ctx.target.k!=='report')return
    for(const x of changes){
      const r=+x.addr.slice(1),col=x.addr[0]
      if(!['K','M'].includes(col)||!Number.isSafeInteger(money(x.raw)))continue
      const kind=col==='M'?'card':type(txt(s,'J'+r))
      if(!kind)continue
      const date=dateOf(val(s,'A'+(r-(kind==='bank'?1:0))),ctx.source.wb)
      if(date&&date.startsWith(ctx.ym))writeIncome(ctx,date,kind,blank(x.raw)?'':money(x.raw),x.before)
    }
  }
  function dailyIncome(ctx,sheet,s,changes){
    const rep=ctx.source.k==='report'
    const area=rep?report(sheet,s):ledger(sheet,s,true)
    if(!area||!['report','monthly'].includes(ctx.target.k))return
    const date=dateOf(val(s,rep?'E5':'D3'),ctx.source.wb)
    if(!date||!date.startsWith(ctx.ym))return
    const col=rep?'C':'B'
    for(const x of changes){
      if(x.addr[0]!==area.col)continue
      const r=+x.addr.slice(1)
      if(r<area.first||r>area.last||!Number.isSafeInteger(money(x.raw)))continue
      const kind=type(txt(s,col+r))
      if(!kind||ctx.previous.has(sheet+'!'+col+r))continue
      if(rows(area).filter(i=>type(txt(s,col+i))===kind).length!==1)continue
      if(!rep&&kind==='bank'&&rows(area).some(i=>/외래정산|중간정산|중도금|퇴원정산/.test(txt(s,col+i))&&money(val(s,area.col+i))))continue
      writeIncome(ctx,date,kind,blank(x.raw)?'':money(x.raw),x.before)
    }
  }
  // Existing vouchers must match by trading date, amount and at least
  // one independent detail. Never post a duplicate to fill an uncertain gap.
  function expenses(doc){
    const result=[]
    for(const sheet of names(doc.wb)){
      const s=doc.wb.Sheets[sheet]
      if(doc.k==='ledger'){
        const date=dateOf(val(s,'D3'),doc.wb),area=ledger(sheet,s,false)
        if(!date||!area||area.col!=='G'||txt(s,'B'+(area.first-1))!=='계정과목')continue
        for(const r of rows(area))result.push({sheet,s,r,date,cols:'DEGB'})
      }else{
        const h=isExpenses(s,4)?4:isExpenses(s,3)?3:0
        if(!h)continue
        const area=table(sheet,s,'E',h,10000)
        for(const r of rows(area)){
          const date=dateOf(val(s,'B'+r),doc.wb)
          if(date)result.push({sheet,s,r,date,cols:'CDEF'})
        }
      }
    }
    return result
  }
  function cards(doc){
    const result=[]
    for(const sheet of names(doc.wb)){
      const s=doc.wb.Sheets[sheet]
      if(isCard(s)){
        for(let r=2;r<=end(s);r++){
          const date=dateOf(val(s,'E'+r),doc.wb)
          if(date)result.push({sheet,s,r,date,cols:'HDF'})
        }
      }else if(isReport(s)){
        const date=dateOf(val(s,'E5'),doc.wb)
        if(!date)continue
        for(const r of rows(report(sheet,s,true)))result.push({sheet,s,r,date,cols:'BDE'})
      }else if(doc.k==='monthly'){
        const h=[3,4].find(i=>isExpensesCard(s,i))
        if(!h)continue
        for(let r=h+1;r<=end(s);r++){
          const date=dateOf(val(s,'B'+r),doc.wb)
          if(date)result.push({sheet,s,r,date,cols:'DFE'})
        }
      }
    }
    return result
  }
  const isExpensesCard=(s,r)=>['지출일','거래처','내역','금액','사용부서'].every((x,i)=>txt(s,'BCDEF'[i]+r)===x)
  function correlate(ctx,reader,isCardLink){
    const {source,target,dirty,previous,issue,put}=ctx
    const original=reader(source),edited=original.filter(x=>dirty.has(x.sheet+'!'+x.r)&&x.date.startsWith(ctx.ym))
    if(!edited.length)return
    const output=reader(target)
    const addr=(o,j)=>o.cols[j]+o.r
    const data=(o,j)=>val(o.s,addr(o,j))
    function old(o,j){
      const key=o.sheet+'!'+addr(o,j)
      return previous.has(key)?previous.get(key).before:data(o,j)
    }
    const present=t=>clean(t).length>1&&!/^(?:소계|합계|총계|공란|-)$/.test(clean(t))
    for(const o of edited){
      const changes=[...o.cols].map((_,i)=>i).filter(i=>previous.has(o.sheet+'!'+addr(o,i)))
      if(!changes.length)continue
      const oldAmount=money(old(o,2)),amount=money(data(o,2))
      if(!oldAmount||!Number.isSafeInteger(amount))continue
      if(isCardLink&&changes.includes(2))continue // statements are a check, not a settlement instruction
      const keyCols=isCardLink?[0,1]:[0,1,3]
      const score=(to,read)=>keyCols.filter(j=>present(old(o,j))&&clean(old(o,j))===clean(read(to,j))).length
      const matches=(all,read)=>all.filter(t=>t.date===o.date&&money(read(t,2))===oldAmount&&score(t,read)>0)
      const choices=matches(output,data)
      if(!choices.length)continue
      if(choices.length!==1||matches(original,old).length!==1){issue('같은 금액과 내역의 거래가 중복되어 반영하지 않았습니다.');continue}
      const t=choices[0]
      if(changes.includes(2)&&score(t,data)<2)continue
      if(isCardLink&&target.k==='card'&&changes.some(j=>!blank(data(t,j))&&clean(data(t,j))!==clean(old(o,j))))continue
      if(changes.some(j=>!blank(data(t,j))&&clean(data(t,j))!==clean(old(o,j))&&clean(data(t,j))!==clean(data(o,j))))continue
      for(const j of changes){
        if(o.s[addr(o,j)]?.f||o.s[addr(o,j)]?.F)continue
        if(j===2&&!amount)continue
        put(t.sheet,addr(t,j),j===2?amount:data(o,j)??'',old(o,j),isCardLink?'카드 사용내역 · 부서':'지출 거래 대조')
      }
    }
  }
  // Only pass a corrected expense through a report line when the amount,
  // category AND a printed vendor or memo agree. Do not allocate report
  // subtotals back to a single transaction, or issue a new payment.
  function reportExpenses(ctx){
    const {source,target,previous,ym,put}=ctx
    if(!['monthly','ledger'].includes(source.k)||target.k!=='report')return
    const original=expenses(source)
    function before(t){
      const addr=t.cols[2]+t.r
      return money(previous.get(t.sheet+'!'+addr)?.before??val(t.s,addr))
    }
    for(const o of original){
      const x=previous.get(o.sheet+'!'+o.cols[2]+o.r)
      if(!x||!o.date.startsWith(ym)||!before(o)||!money(x.raw))continue
      const category=txt(o.s,o.cols[3]+o.r)
      const detail=[0,1].map(i=>txt(o.s,o.cols[i]+o.r)).filter(t=>t.length>1&&t!==category)
      if(!category||!detail.length||original.filter(t=>t.date===o.date&&before(t)===before(o)&&txt(t.s,t.cols[3]+t.r)===category).length!==1)continue
      const sheet=uniqueSheet(ctx,'report',o.date)
      if(!sheet)continue
      const s=target.wb.Sheets[sheet],income=report(sheet,s)
      if(!income||txt(s,'B'+(income.last+2))!=='지출')continue
      const spending=table(sheet,s,'D',income.last+1)
      const matches=rows(spending).filter(i=>money(val(s,'D'+i))===before(o)&&txt(s,'C'+i)===category&&
        txt(s,'E'+i).split('·').some(t=>detail.includes(t)))
      if(matches.length===1)put(sheet,'D'+matches[0],money(x.raw),x.before,'보고서 지출 금액 대조')
    }
  }
  // Tax-invoice rows identify the corresponding expense only when the
  // printed counterparty and the net amount plus VAT both agree. A changed
  // classification may then carry over, never an inferred tax amount.
  function invoices(ctx){
    const out=expenses(ctx.target)
    if(!out.length)return
    const all=[]
    for(const sheet of names(ctx.source.wb)){
      const s=ctx.source.wb.Sheets[sheet]
      for(let h=1;h<=Math.min(25,end(s));h++){
        const cols=[...'ABCDEFGHIJKLMNOPQRSTUV']
        function find(regex){
          const c=cols.filter(c=>regex.test(txt(s,c+h)))
          return c.length===1?c[0]:''
        }
        const dateCol=find(/^(작성일자|거래일자|작성일)$/),payee=find(/^(거래처명|상호|거래처|공급자상호)$/)
        const price=find(/^공급가액$/),vat=find(/^(세액|부가세)$/),subject=find(/^(사용과목|계정과목)$/)
        if(!dateCol||!payee||!price||!vat||!subject||!/매입/.test(clean(sheet)+txt(s,'A1')+txt(s,'D3')))continue
        for(let i=h+1;i<=end(s);i++){
          const date=dateOf(val(s,dateCol+i),ctx.source.wb)
          const name=txt(s,payee+i)
          if(!date||!name||[price,vat].some(c=>s[c+i]?.f||blank(val(s,c+i))))continue
          const amount=money(val(s,price+i))+money(val(s,vat+i))
          if(amount>0)all.push({sheet,s,date,name,amount,a:subject+i})
        }
        break
      }
    }
    for(const o of all){
      const x=ctx.previous.get(o.sheet+'!'+o.a)
      if(!x||!o.date.startsWith(ctx.ym)||!clean(x.raw)||all.filter(t=>t.name===o.name&&t.amount===o.amount&&t.date===o.date).length!==1)continue
      const hit=out.filter(t=>t.date===o.date&&txt(t.s,'C'+t.r)===o.name&&money(val(t.s,'E'+t.r))===o.amount)
      if(hit.length===1)ctx.put(hit[0].sheet,'F'+hit[0].r,x.raw,x.before,'매입 계정과목')
    }
  }
  function plan({source,target,changes,day,ym,standardFlow}){
    const result={edits:[],issues:[],matched:0}
    if(!routes[source.k]?.includes(target.k)||source.g!==target.g||!source.g||!changes.length)return result
    if(standardFlow&&source.k==='ledger'&&['monthly','report'].includes(target.k))return result
    const previous=new Map(),dirty=new Set(),pending=new Map(),rejected=new Set(),visible=new Set(names(source.wb))
    for(const x of changes){
      if(!visible.has(x.sheet))continue
      previous.set(x.sheet+'!'+x.addr,x)
      dirty.add(x.sheet+'!'+x.addr.match(/\d+$/)?.[0])
    }
    const issue=t=>{if(!result.issues.includes(t))result.issues.push(t)}
    function put(sheet,addr,raw,expected,reason){
      const s=target.wb.Sheets[sheet],cell=s?.[addr],key=sheet+'!'+addr
      if(!s||s['!protect']||target.legacy&&!cell||cell?.f||cell?.F||cell?.t==='e'||rejected.has(key))return
      if(same(raw,cell?.v)){result.matched++;return}
      if(pending.has(key)&&pending.get(key).raw!==raw){
        pending.delete(key);rejected.add(key);issue('연관 자료 사이에 값이 달라 원본을 유지했습니다.');return
      }
      const edit={sheet,addr,raw,reason}
      if(expected!==undefined&&expected!==null&&!blank(expected))edit.expected=expected
      pending.set(key,edit)
    }
    const ctx={source,target,previous,dirty,put,issue,ym:ym||day.slice(0,7)}
    if(['bank','receipt','cash'].includes(source.k)){
      if(!['bank','receipt','cash'].includes(target.k)&&source.g!==2)return result
      accountRows(ctx)
    }else if(source.k==='sales')invoices(ctx)
    else if([source.k,target.k].includes('card'))correlate(ctx,cards,true)
    else{
      if(['ledger','monthly','expense'].includes(source.k)&&['ledger','monthly'].includes(target.k))correlate(ctx,expenses,false)
      if(source.g===2&&['report','monthly'].includes(target.k)){
        reportExpenses(ctx)
        for(const sheet of new Set([...previous.values()].map(x=>x.sheet))){
          const s=source.wb.Sheets[sheet],xs=changes.filter(x=>x.sheet===sheet)
          if(source.k==='monthly'&&isMonth(s))monthEntries(ctx,sheet,s,xs)
          else if(['ledger','report'].includes(source.k))dailyIncome(ctx,sheet,s,xs)
        }
      }
    }
    result.edits=[...pending.values()]
    return result
  }
  self.RelCash={routes,accept,period,plan,subtotals}
})()
