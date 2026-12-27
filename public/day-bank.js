// Local read-only comparison. The index gets a boolean, the UI gets counts
// and cell references. No statement text or account numbers leave the worker.
;(()=>{
  'use strict'
  const clean=v=>String(v??'').normalize('NFKC').replace(/\s+/g,'')
  const text=(s,a)=>clean(s[a]?.v)
  const visible=wb=>(wb?.SheetNames||[]).flatMap((n,i)=>
    wb.Workbook?.Sheets?.[i]?.Hidden||!wb.Sheets[n]?[]:[{s:wb.Sheets[n],n,i,old:!!wb.Workbook?.WBProps?.date1904}])
  function date(v,old){
    if(typeof v==='number'&&v>0&&v<100000)
      return new Date((Math.floor(v)+(old?1462:0)-25569)*86400000).toISOString().slice(0,10)
    const m=String(v??'').trim().match(/^((?:19|20|21)\d{2})[년./-]\s*(\d\d?)[월./-]\s*(\d\d?)(?:일|\.)?(?:[ T].*)?$/)
    const d=m&&m[1]+'-'+m[2].padStart(2,'0')+'-'+m[3].padStart(2,'0')
    return d&&Number.isFinite(Date.parse(d))&&new Date(d).toISOString().slice(0,10)===d?d:''
  }
  function amount(c){
    if(!c||c.t==='z'||!c.f&&!c.F&&c.t!=='e'&&!clean(c.v))return 0
    const v=clean(c.v)
    if(c.t==='e'||!/^([0-9]+|\d{1,3}(?:,\d{3})+)원?$/.test(v))return NaN
    const n=Number(v.replace(/[,원]/g,''))
    return Number.isSafeInteger(n)?n:NaN
  }
  function header({s}){
    for(let r=1;r<=32;r++){
      const get=c=>text(s,c+r)
      const d=['A','B'].find(c=>/^거래일(?:시|자)?$/.test(get(c)))
      if(!d)continue
      const cols=[...'CDEFGHIJ']
      const inc=cols.filter(c=>/^(입금|맡기신)(금액|액)?(\(원\))?$/.test(get(c)))
      const out=cols.filter(c=>/^(출금|찾으신)(금액|액)?(\(원\))?$/.test(get(c)))
      if(inc.length!==1||out.length!==1||!cols.some(c=>/^(거래후|현재)?잔액(\(원\))?$/.test(get(c))))continue
      const labels=cols.map(get).join('/')
      const bank=/내통장표시/.test(labels)?'국민':/의뢰인\/수취인/.test(labels)?'하나':
        /맡기신/.test(labels)||d==='A'&&inc[0]==='D'&&out[0]==='C'&&get('B')==='내용'&&get('G')==='비고'?'새마을':''
      return {r,d,inc:inc[0],out:out[0],bank}
    }
  }
  const number=v=>clean(v).match(/(?:^|[^\d])((?:\d{2,6}-){2,4}\d{1,6}|\d{10,16})(?!\d)/)?.[1].replaceAll('-','')||''
  const bankOf=v=>clean(v).replace(/^KB/i,'국민').replace(/^MG/i,'새마을').match(/국민|하나|새마을|기업|농협|신한|우리|수협|신협|카카오|부산|대구|경남|우체국/)?.[0]||''
  function identity(s,h){
    let id='',name='',group=0
    for(let r=1;r<h.r;r++)for(const c of 'ABCDEF'){
      const v=text(s,c+r),next=text(s,String.fromCharCode(c.charCodeAt(0)+1)+r)
      if(/^계좌번호/.test(v))id||=number(v)||number(next)
      if(/^(은행명|금융기관|계좌종류|계좌명|계좌:)/.test(v))name||=bankOf(v)||bankOf(next)
      if(/^예금주/.test(v))group=/아키디[컬칼]/.test(v+next)?3:/상가/.test(v+next)?1:0
    }
    return {bank:name||h.bank,id,group}
  }
  function ledger(wb,day,g){
    const list=visible(wb).filter(({n})=>{
      const m=clean(n).match(/^(\d{4})[년.\/-]?(\d{1,2})월?$/)
      return m&&m[1]+'-'+m[2].padStart(2,'0')===day.slice(0,7)
    })
    if(list.length!==1)return
    const {s,old}=list[0],title=text(s,'A2')
    if((g===1?/아키디[컬칼]/:/상가/).test(title)||text(s,'K6')!=='수입'||text(s,'O6')!=='지출')return
    const ranges=[]
    for(const a in s){
      if(!/^S\d+$/.test(a))continue
      const m=clean(s[a].f).replaceAll('$','').match(/^SUM\(S(\d+):[SV](\d+)\)$/i)
      if(!m)continue
      const first=+m[1],last=+m[2],end=+a.slice(1)
      if(first<10||first>last||last>=end||end>10000||text(s,'C'+(first-1))!=='날짜'||text(s,'S'+(first-1))!=='금액')continue
      const label=text(s,'A'+(first-2))
      if(/(수입|지출)내역/.test(label))ranges.push({first,last,end,dir:label.includes('수입')?'inc':'out'})
    }
    ranges.sort((a,b)=>a.first-b.first)
    if(ranges.length!==2||ranges[0].dir!=='inc'||ranges[1].dir!=='out'||ranges[0].end>=ranges[1].first)return
    const accounts=[],entries=[]
    for(let i=7;i<ranges[0].first-2;i++){
      const name=text(s,'A'+i),bank=bankOf(name)
      if(bank)accounts.push({bank,id:number(name)||number(text(s,'AI'+i)),name:name.replace(/은행|금고/g,''),i})
    }
    for(const {first,last,end,dir} of ranges)for(let r=first;r<end;r++){
      if(date(s['C'+r]?.v,old)!==day)continue
      const v=amount(s['S'+r])
      if(v===0)continue
      const merge=s['!merges']?.find(({s,e})=>s.c===0&&e.c<=1&&s.r>=first-1&&s.r<=r-1&&e.r>=r-1)
      const tag=text(s,'A'+(merge?merge.s.r+1:r)),bank=bankOf(tag),id=number(tag)
      const candidates=accounts.filter(a=>a.bank===bank)
      const options=candidates.length===1?candidates:candidates.filter(a=>id?a.id===id:a.name===tag.replace(/은행|금고/g,''))
      const account=options.length===1&&(!id||id===options[0].id)?options[0]:null
      entries.push({dir,v:r<=last?v:NaN,account,addr:'S'+r})
    }
    return {accounts,entries}
  }
  const scan=wb=>visible(wb).some(item=>!!header(item))
  function check(wb,ledgerWb,day,g){
    if(![1,3].includes(g)||date(day)!==day)return null
    const tabs=visible(wb).map(t=>({...t,h:header(t)})).filter(t=>t.h)
    if(!tabs.length)return null
    const result={recognized:true,active:false,count:0,matched:0,issues:[],notes:[],accountRows:[]}
    const groups=new Map(),warnings=new Map()
    const warn=(why,ref)=>{
      if(!warnings.has(why))warnings.set(why,[])
      warnings.get(why).push(ref)
    }
    let book
    for(const {s,i,h,old} of tabs){
      const tx=[]
      for(const a in s){
        if(a[0]!==h.d||!/^([AB])\d+$/.test(a)||+a.slice(1)<=h.r||date(s[a]?.v,old)!==day)continue
        const r=a.slice(1),inc=amount(s[h.inc+r]),out=amount(s[h.out+r])
        // Some statements list zero interest. A dated row with both amount
        // cells erased instead needs review, even if it was the only row.
        if(inc===0&&out===0&&(text(s,h.inc+r)||text(s,h.out+r)))continue
        const addr=(tabs.length>1?(i+1)+'번 시트 ':'')+(inc!==0?h.inc:h.out)+r
        tx.push({addr,dir:inc?'inc':'out',v:Number.isFinite(inc+out)&&inc+out>0&&!(inc&&out)?inc+out:NaN})
      }
      if(!tx.length)continue
      result.count+=tx.length
      book??=ledger(ledgerWb,day,g)
      const {bank,id,group}=identity(s,h)
      const cand=book?.accounts.filter(a=>a.bank===bank)||[]
      const accounts=cand.filter(a=>a.id?id===a.id:cand.length===1)
      if(!book||group&&group!==g||accounts.length!==1){
        const reason=!book?'경리일보 월·사업장·합계 범위 확인':group&&group!==g?'예금주 사업장 불일치':'은행 또는 계좌번호 확인 필요'
        for(const t of tx)warn(reason,t.addr)
        continue
      }
      const account=accounts[0]
      if(!groups.has(account))groups.set(account,[])
      groups.get(account).push(...tx)
    }
    result.active=result.count>0
    for(const [account,tx] of groups){
      result.accountRows.push(account.i)
      if(!account.id&&!result.notes.length)result.notes.push('경리일보에 계좌번호가 없어 은행별 단일 계좌 구분으로 대조했습니다.')
      const pending=book.entries.filter(e=>e.account===account)
      for(const t of tx){
        if(!Number.isFinite(t.v)){warn('입출금 구분 또는 금액 확인 필요',t.addr);continue}
        const i=pending.findIndex(e=>e.dir===t.dir&&e.v===t.v)
        if(i<0)warn('통장과 일치하는 경리일보 거래 없음',t.addr)
        else{pending.splice(i,1);result.matched++}
      }
      for(const e of pending)warn('경리일보와 일치하는 통장 거래 없음',e.addr)
    }
    for(const [why,refs] of warnings)result.issues.push(why+' '+refs.length+'건 · '+refs.slice(0,6).join(', ')+(refs.length>6?' 외 '+(refs.length-6)+'건':''))
    return result
  }
  self.DayBank={scan,check}
})()
