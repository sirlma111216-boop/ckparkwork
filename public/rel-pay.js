// Only edited records are propagated. Identity values are used inside this
// worker for comparison, never included in a patch, diagnostic or journal.
;(()=>{
  'use strict'
  const routes={
    payroll:['transfer','tax','payroll'],staff:['staff','payroll'],attendance:['payroll'],insurance:['payroll'],
    careWork:['carePay'],carePay:['carePay','tax'],pension:['pension']
  }
  const txt=v=>String(v??'').normalize('NFKC').replace(/[\s\u200b]+/g,'')
  const at=(s,a)=>txt(s[a]?.v)
  const num=v=>{
    if(typeof v==='number')return Number.isSafeInteger(v)?v:null
    const t=txt(v)
    if(!/^-?(?:\d{1,14}|\d{1,3}(?:,\d{3}){1,4})원?$/.test(t))return null
    const n=Number(t.replace(/[,원]/g,''))
    return Number.isSafeInteger(n)?n:null
  }
  const month=v=>{
    const m=txt(v).match(/(?:^|\D)((?:19|20|21)\d\d)[년.\/_-](1[0-2]|0?[1-9])(?!\d)/)||
      txt(v).match(/^((?:19|20|21)\d\d)(1[0-2]|0[1-9])$/)
    return m?m[1]+'-'+m[2].padStart(2,'0'):''
  }
  function date(v,wb){
    if(typeof v==='number'&&v>10000&&v<100000)
      return new Date((Math.floor(v)+(wb.Workbook?.WBProps?.date1904?1462:0)-25569)*86400000).toISOString().slice(0,10)
    const d=txt(v).match(/^(\d{4}|\d{2})[년.\/-](\d\d?)[월.\/-](\d\d?)[일.]?$/)
    if(!d)return ''
    const iso=(d[1].length===2?'20':'')+d[1]+'-'+d[2].padStart(2,'0')+'-'+d[3].padStart(2,'0')
    return Number.isFinite(Date.parse(iso))&&new Date(iso).toISOString().startsWith(iso)?iso:''
  }
  const visible=(s,a)=>{
    const {r,c}=XLSX.utils.decode_cell(a)
    return !s['!rows']?.[r]?.hidden&&!s['!cols']?.[c]?.hidden
  }
  const sheets=wb=>wb.SheetNames.filter((n,i)=>!wb.Workbook?.Sheets?.[i]?.Hidden&&wb.Sheets[n]&&!wb.Sheets[n]['!protect']&&!/예시|샘플|작성방법|example|sample|validation/i.test(n))
  const end=s=>Math.min(30000,XLSX.utils.decode_range(s['!ref']||'A1').e.r+1)
  const ID=v=>/^\d{13}$/.test(txt(v).replace(/-/g,''))?txt(v).replace(/-/g,''):''
  const valid=x=>x&&!/^(?:총?합계|총계|소계|계$|사원명|성명|이름|직원명|구분|합계.*명)/.test(x)
  const sameMonth=(s,n,ym)=>[n,s.H1?.v,s.A1?.v,/급여내역/.test(at(s,'B11'))?s.B11.v:''].every(v=>!month(v)||month(v)===ym)
  function unique(rows,fn){
    const candidates=rows.filter(fn)
    return candidates.length===1?candidates[0]:null
  }
  function index(rows,fn){
    const map=new Map()
    for(const row of rows){
      const k=fn(row)
      if(k)map.set(k,map.has(k)?null:row)
    }
    return map
  }
  function accept(source,target){
    if(!source.g||source.g!==target.g||!routes[source.k]?.includes(target.k))return false
    if(source.id!=null&&source.id===target.id||!source.ym||month(source.ym)!==source.ym)return false
    if(source.ym===target.ym||source.k==='pension'&&/입금명부/.test(txt(target.path)))return true
    if(source.k==='payroll'&&target.k==='tax'){
      const [year,m]=source.ym.split('-').map(Number)
      return new Date(Date.UTC(year,m,1)).toISOString().slice(0,7)===target.ym
    }
    return false
  }
  function period({source,changes,day,ym}){
    const tabs=[...new Set(changes.map(e=>month(e.sheet)).filter(Boolean))]
    if(tabs.length===1&&['pension','staff'].includes(source.k))return tabs[0]
    return ym||day?.slice(0,7)||source.ym
  }
  function plan({source,target,changes,ym}){
    const issues=new Set(),edits=[],held=new Set(),seen=new Map()
    let matched=0,scope='personnel'
    const result=()=>({edits:edits.filter(e=>!held.has(e)),issues:[...issues],matched,scope})
    if(!accept(source,target)||!ym||!changes?.length)return result()
    if(source.ym!==ym)return result()
    const wb=source.wb,tw=target.wb
    const current=SheetCalc.create(wb,{edits:changes})
    const prior=SheetCalc.create(wb,{edits:changes.map(e=>({...e,raw:e.before??''}))})
    const get=(sheet,a,old=false)=>{
      if(!a||wb.Sheets[sheet][a]?.t==='e')return
      const q=(old?prior:current)(sheet,a)
      if(!q.stale)return q.value
    }
    const input=new Map()
    for(const e of changes){
      if(!input.has(e.sheet))input.set(e.sheet,new Set())
      input.get(e.sheet).add(e.addr)
    }
    const add=(sheet,addr,raw,expected,reason)=>{
      const s=tw.Sheets[sheet],c=s[addr]
      if(raw==null||raw===''||raw===expected||c?.f||c?.F||c?.t==='e'||c?.t==='b'||target.legacy&&!c||!visible(s,addr))return
      matched++
      if(c?.v===raw)return
      const key=sheet+'\0'+addr,prior=seen.get(key)
      if(prior){
        if(prior.raw!==raw||prior.expected!==expected){
          held.add(prior)
          issues.add('같은 칸에 서로 다른 값이 연결되어 반영을 보류했습니다.')
        }
        return
      }
      const entry={sheet,addr,raw,reason}
      if(expected!=null&&expected!=='')entry.expected=expected
      edits.push(entry);seen.set(key,entry)
    }
    for(const sheet of sheets(wb)){
      const touched=input.get(sheet)
      if(!touched?.size)continue
      const ws=wb.Sheets[sheet]
      if(!sameMonth(ws,sheet,ym))continue
      const src={ws,sheet,wb,ym,touched,get:(a,old)=>get(sheet,a,old),issues,source,target}
      for(const name of sheets(tw)){
        const dst=tw.Sheets[name]
        const ctx={...src,dst,name,variant:t=>{scope=t},put:(a,...args)=>add(name,a,...args)}
        if(source.k==='payroll'&&target.k==='tax'){cover(ctx);continue}
        if(!sameMonth(dst,name,ym))continue
        if(source.k==='pension')pension(ctx)
        else if(/^care/.test(source.k))care(ctx)
        else records(ctx)
      }
    }
    return result()
  }

  // Withholding forms often have a filing date in the following month.
  // Never use the wage book's gross total for the taxable total field.
  function cover({ws,sheet,wb,ym,dst,name,get,touched,put,issues}){
    if(!/근로소득/.test(at(dst,'B7'))||!/인원/.test(at(dst,'C8'))||!/급여/.test(at(dst,'D8'))||
      !/소득세/.test(at(dst,'E8'))||!/주민세|지방소득세/.test(at(dst,'F8')))return
    const m=at(dst,'A5').match(/(?:(\d{4})년)?(\d{1,2})월귀속/)
    if(!m)return
    const filed=month(dst.A2?.v)
    const year=m[1]||filed&&(+filed.slice(0,4)-(+m[2]>+filed.slice(5)?1:0))
    if(!year||year+'-'+m[2].padStart(2,'0')!==ym)return
    const book=self.readWageBook?.({SheetNames:[sheet],Sheets:{[sheet]:ws},Workbook:wb.Workbook})
    if(!book||book.ym!==ym||book.incomplete||!book.rows.length)return
    const ids=index(book.rows,p=>p.id)
    if(book.rows.some(p=>!p.id||!ids.get(p.id)||touched.has(p.addr.id)||touched.has(p.addr.name)))return
    for(const [field,cell] of [['tax','E9'],['local','F9']]){
      const list=book.rows.map(p=>p.addr[field])
      if(list.some(a=>!a)||!list.some(a=>touched.has(a)))continue
      const sum=old=>{
        let total=0
        for(const a of list){
          const n=num(get(a,old))
          if(n==null){
            if(!book.total||ws[a]?.f||ws[a]?.F||ws[a]?.t==='e'||txt(get(a,old)))return null
          }else total+=n
        }
        return Number.isSafeInteger(total)?total:null
      }
      const before=sum(true),now=sum(false),footer=book.total?.addr[field]
      if(now==null||before==null||footer&&num(get(footer,true))!==before&&num(get(footer))!==now){
        issues.add('급여대장 공제액 합계와 직원별 합산액을 확인하세요.')
        continue
      }
      if(at(dst,'C9')&&num(dst.C9.v)!==list.length){
        issues.add('급여대장과 근로소득 인원이 달라 자동 반영을 보류했습니다.')
        continue
      }
      if(!at(dst,'C9'))put('C9',list.length,null,'급여대장 인원')
      put(cell,now,before,'급여대장 근로소득 공제액 합산')
    }
  }

  // Match a complete resident number and name locally. A split shift, a
  // duplicate, or a manual adjustment is not interchangeable with a full day.
  function care({ws,dst,sheet,ym,touched,get,put,issues,variant}){
    const pay=s=>at(s,'B2')==='성명'&&/근무일/.test(at(s,'C2'))&&/지급액/.test(at(s,'G2'))&&/주민/.test(at(s,'H2'))
    if(pay(ws)&&at(dst,'B4')==='성명'&&at(dst,'E4')==='산정액'&&/주민/.test(at(dst,'C4'))&&/원천징수/.test(at(dst,'F4'))){
      variant('care-filing')
      const ids=(s,c,r)=>ID(s[c+r]?.v)
      const lookup=(s,c,start)=>index(Array.from({length:Math.max(0,end(s)-start+1)},(_,i)=>i+start),r=>ids(s,c,r))
      const from=lookup(ws,'H',3),to=lookup(dst,'C',6)
      for(const r of new Set([...touched].filter(a=>/^[CE]\d+$/.test(a)).map(a=>+a.slice(1)))){
        const id=ids(ws,'H',r),n=to.get(id)
        if(!id||from.get(id)!==r||!n||!valid(at(ws,'B'+r))||at(ws,'B'+r)!==at(dst,'B'+n)||
            touched.has('B'+r)||touched.has('H'+r)||touched.has('D'+r))continue
        const formula=(s,a)=>txt(s[a]?.f).replace(/\$/g,'').toUpperCase()
        if(formula(ws,'G'+r)!=='C'+r+'*E'+r||formula(dst,'J'+n)!=='E'+n+'/0.967'||formula(dst,'I'+n)!=='E'+n+'+H'+n)continue
        const amount=old=>{
          const days=num(get('C'+r,old)),rate=num(get('E'+r,old)),gross=num(get('D'+r,old))
          if(days==null||days<0||days>31||rate==null||rate<=0||gross==null||rate>gross)return null
          const value=days*rate
          return Number.isSafeInteger(value)?value:null
        }
        const expected=amount(true),raw=amount(false)
        if(expected==null||raw==null){issues.add('간병비의 근무일수와 단가를 확인하세요.');continue}
        put('E'+n,raw,expected,'간병비 차인지급액 → 신고용 산정액')
      }
    }
    // A room headcount is never a substitute for a person's worked days.
    if(at(ws,'C2')==='성명'&&/간병료/.test(at(ws,'B2'))&&/근무일/.test(at(ws,'D2'))&&pay(dst)){
      variant('care-days')
      const targets=index(Array.from({length:Math.max(0,end(dst)-2)},(_,i)=>i+3),r=>at(dst,'B'+r))
      const names=index(Array.from({length:Math.max(0,end(ws)-2)},(_,i)=>i+3),r=>at(ws,'C'+r))
      const days=Array.from({length:31},(_,i)=>XLSX.utils.encode_col(i+4))
      for(const [name,r] of names){
        const t=targets.get(name)
        if(!valid(name)||!r||!t||!days.some(c=>touched.has(c+r))||touched.has('C'+r)||touched.has('B'+r))continue
        const rate=num(get('B'+r))
        if(!rate||rate!==num(dst['E'+t]?.v))continue
        const count=old=>days.filter(c=>txt(get(c+r,old))==='DN').length
        const before=count(true)
        if(before!==num(get('D'+r,true))||before!==num(dst['C'+t]?.v))continue
        put('C'+t,count(false),before,'개인 근무표 DN 일수')
      }
    }
  }
  function pension({ws,dst,ym,target,name,touched,get,put,issues,variant}){
    if(!/성명|가입자명/.test(at(ws,'A4'))||!/전월/.test(at(ws,'B4'))||!/부담금/.test(at(ws,'C4'))||month(ws.A2?.v)!==ym)return
    if(!/성명|가입자명/.test(at(dst,'A12'))||!/주민/.test(at(dst,'B12'))||!/(기업|사용자)부담금/.test(at(dst,'C13')))return
    if((month(name)||month(target.path?.split(/[\\/]/).pop())||target.ym)!==ym)return
    variant('pension-deposit')
    const roster=(s,first)=>{
      const rows=[]
      for(let i=first;i<=Math.min(end(s),first+1000);i++){
        const title=at(s,'A'+i)
        if(/^(합계|총계|계)$/.test(title))break
        if(valid(title))rows.push(i)
      }
      return index(rows,r=>at(s,'A'+r))
    }
    const src=roster(ws,5),dest=roster(dst,14)
    for(const [person,r] of src){
      const n=dest.get(person)
      if(!r||!n||!touched.has('C'+r)||touched.has('A'+r))continue
      const old=num(get('C'+r,true)),value=num(get('C'+r))
      const rosterMatches=src.size>1&&dest.size===src.size&&[...src].every(([k,i])=>i&&dest.get(k))
      if(value==null||value<0||!rosterMatches||!ID(dst['B'+n]?.v)){
        issues.add('퇴직연금 가입자 명단과 부담금을 확인하세요.');continue
      }
      put('C'+n,value,old,'퇴직연금 명단의 기업부담금')
    }
  }

  const names={
    id:/^(사번|사원번호|사원코드|직원코드|직원번호)$/,person:/^(성명|직원명|이름|사원명|수취인명?|예금주)$/,
    resident:/^주민(등록)?번호$/,dept:/^(소속|부서|부서명)$/,position:/^(직급명?|직위)$/,join:/^입사일자?$/,leave:/^퇴사일자?$/,
    base:/^기본급$/,gross:/^(지급합계|총지급액|지급총액)$/,deduct:/^(공제합계|총공제액|공제총액)$/,
    net:/^(차인지급액?|실수령액?|실지급액|이체금액|이체액|지급액|입금금액)$/,
    tax:/^(근로)?소득세$/,local:/^(주민세|지방소득세)$/,pension:/^국민연금(보험료)?$/,health:/^건강보험료?$/,
    care:/^(노인)?(장기)?요양보험료?$/,employment:/^고용보험료?$/,bank:/^은행(명|코드)?$/,account:/^(입금|수취|지급)?계좌(번호)?$/,
    days:/^근무일수$/,late:/^지각횟수$/,early:/^조퇴횟수$/,annual:/^연차일수$/,period:/^(귀속|지급|부과)(연|년)?월$/
  }
  function people(wb,sheet,kind,ym){
    const s=wb.Sheets[sheet],rows=[]
    if(kind==='payroll'&&/^(사번|사원번호)$/.test(at(s,'A6'))&&self.readWageBook){
      const book=self.readWageBook({Sheets:{[sheet]:s},SheetNames:[sheet],Workbook:wb.Workbook})
      if(book){
        if(book.ym!==ym||book.incomplete)return []
        return book.rows.map(p=>({r:p.r,id:p.id,person:p.name,join:p.join,addr:{...p.addr,person:p.addr.name,position:'B'+(p.r+1)},parts:book.parts}))
      }
    }
    let fields
    const h=Math.min(end(s),80)
    for(let r=1;r<=end(s);r++){
      if(r<=h){
        const found={},dup=new Set()
        for(let c=0;c<38;c++){
          const col=XLSX.utils.encode_col(c)
          const label=at(s,col+r).replace(/\((?:근로자|본인|개인)(?:부담금?)?\)$/,'').replace(/\(원\)$/,'')
          if(!label)continue
          for(const [k,re] of Object.entries(names))if(re.test(label)){
            if(found[k])dup.add(k)
            else found[k]=col
            break
          }
        }
        for(const k of dup)delete found[k]
        if(found.person&&(found.id||found.join||found.resident||found.net)){
          fields=found
          continue
        }
      }
      if(!fields){
        if(r>h)break
        continue
      }
      const addr=Object.fromEntries(Object.entries(fields).map(([k,v])=>[k,v+r]))
      const person=at(s,addr.person)
      if(!valid(person)||person.length>60)continue
      if(addr.period&&month(s[addr.period]?.v)!==ym)continue
      const value=k=>addr[k]?s[addr[k]]?.v:undefined
      rows.push({r,person,id:txt(value('id')),join:date(value('join'),wb),resident:ID(value('resident')),addr,
        bank:txt(value('bank')),account:txt(value('account')).replace(/-/g,'')})
    }
    return rows
  }
  function records({ws,sheet,wb,source,target,name,dst,ym,get,touched,put,issues,variant}){
    const a=people(wb,sheet,source.k,ym)
    if(!a.length||!a.some(x=>Object.values(x.addr).some(k=>touched.has(k))))return
    const b=people(target.wb,name,target.k,ym)
    if(!b.length)return
    const byID=rows=>index(rows,x=>x.id)
    const ids=byID(a),dest=byID(b),accounts=index(b,x=>x.account&&x.bank+'|'+x.account)
    const residents=index(a,x=>x.resident),destResidents=index(b,x=>x.resident)
    const admissions=index(a,x=>x.join&&x.person+'|'+x.join)
    const byName=rows=>index(rows,x=>x.person),left=byName(a),right=byName(b)
    const staff=source.k==='staff',tx=target.k==='transfer'
    const flags=x=>['id','person','resident','bank','account','period'].some(k=>x.addr[k]&&touched.has(x.addr[k]))
    // Older transfer exports have no employee code. An individual name
    // is never sufficient to create a payment. Require an established
    // same-month roster with corroborating amounts and a verified prior
    // amount on that very row. Never create accounts or change identities.
    const supports=a.filter(x=>{
      const y=right.get(x.person)
      return y&&left.get(x.person)&&!flags(x)&&!y.id&&x.addr.net&&y.addr.net&&
        num(get(x.addr.net,true))>0&&num(get(x.addr.net,true))===num(dst[y.addr.net]?.v)
    }).length
    const fields=staff?['dept','position','join','leave']:source.k==='attendance'?['days','late','early','annual']:
      source.k==='insurance'?['pension','health','care','employment']:['base','gross','deduct','net','tax','local','pension','health','care','employment']
    for(const x of a){
      if(flags(x))continue
      const a0=x.addr
      if(!fields.some(k=>touched.has(a0[k]))&&!(tx&&ws[a0.net]?.f))continue
      const oldJoin=a0.join?date(get(a0.join,true),wb):''
      const options=b.filter(y=>y.person===x.person&&(!staff||target.k!=='staff'||!!a0.leave===!!y.addr.leave))
      let y=x.id&&ids.get(x.id)===x?dest.get(x.id):null
      if(x.resident&&(residents.get(x.resident)!==x||destResidents.get(x.resident)===null))continue
      if(!y&&x.resident)y=unique(options,z=>z.resident===x.resident)
      if(!y&&oldJoin&&admissions.get(x.person+'|'+x.join)===x)y=unique(options,z=>z.join===oldJoin)
      const exact=!!y
      if(!exact&&tx&&supports>=3&&supports>=a.length*0.8&&left.get(x.person)===x){
        const candidate=right.get(x.person)
        if(candidate&&!candidate.id&&num(get(a0.net,true))>0&&num(get(a0.net,true))===num(dst[candidate.addr.net]?.v))
          y=candidate
      }
      if(!y||y.person!==x.person||x.id&&y.id&&(x.id!==y.id||!ids.get(x.id)||!dest.get(x.id))||
        x.resident&&y.resident&&x.resident!==y.resident||oldJoin&&y.join&&oldJoin!==y.join)continue
      if(staff&&target.k==='staff'){
        // An employee can have multiple appointments. Match the exact
        // admission or departure table and the actual event period.
        const when=a0.leave?date(get(a0.leave),wb):x.join
        if(!when||when.slice(0,7)!==ym)continue
      }
      if(tx){
        if(!a0.gross||!a0.deduct||!a0.net||!y.addr.net||!y.bank||!/^\d{5,20}$/.test(y.account)||
            accounts.get(y.bank+'|'+y.account)!==y||x.account&&(x.account!==y.account||x.bank!==y.bank))continue
        if(x.join&&x.join.slice(0,7)>ym||a0.leave&&date(get(a0.leave),wb)&&date(get(a0.leave),wb).slice(0,7)<ym)continue
        const net=num(get(a0.net)),gross=num(get(a0.gross)),deduct=num(get(a0.deduct))
        const old=num(get(a0.net,true))
        if(net===old)continue
        const subtotal=parts=>parts.reduce((total,[col,offset])=>{
          const addr=col+(x.r+offset),v=get(addr)
          if(!txt(v)&&!ws[addr]?.f&&!ws[addr]?.F&&ws[addr]?.t!=='e')return total
          return total+(num(v)??NaN)
        },0)
        if(!net||net<0||gross==null||deduct==null||gross-deduct!==net||
            x.parts&&(subtotal(x.parts.gross)!==gross||subtotal(x.parts.deduct)!==deduct)){
          issues.add('급여 지급액과 공제·차인지급액이 일치할 때 이체 명단에 반영됩니다.')
          continue
        }
        if(!exact&&touched.has(a0.net)&&!touched.has(a0.gross)&&!touched.has(a0.deduct))continue
        variant('net-payment')
        put(y.addr.net,net,old,'동일 월 급여 실수령액')
        continue
      }
      const matchingDateSystem=!!wb.Workbook?.WBProps?.date1904===!!target.wb.Workbook?.WBProps?.date1904
      for(const key of fields){
        const from=a0[key],to=y.addr[key]
        if(!from||!to||!touched.has(from))continue
        const now=get(from),old=get(from,true)
        if(['join','leave'].includes(key)){
          if(!matchingDateSystem||!date(now,wb)||(!x.resident&&!x.id&&key==='join'))continue
          if(typeof now==='number'&&dst[to]?.v&&typeof dst[to].v!=='number')continue
        }else if(['dept','position'].includes(key)){
          if(typeof now!=='string'||!txt(now)||now.length>50||/^[=+@-]/.test(now))continue
        }else if(num(now)==null||typeof now!=='number')continue
        variant(staff?'employee-events':source.k==='payroll'?'same-payroll':'payroll-inputs')
        put(to,now,old,staff?'입·퇴사 기록':source.k==='attendance'?'근태 집계':source.k==='insurance'?'보험료 공제':'급여대장 동일 항목')
      }
    }
  }
  self.RelPay={routes,accept,period,plan}
})()
