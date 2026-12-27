// Local, read-only comparison of dated expense proposals. A payment and a
// proposal are distinct documents even when their amounts happen to agree.
;(()=>{
  'use strict'
  const clean=v=>String(v??'').normalize('NFKC').replace(/\s+/g,'')
  const text=(s,a)=>clean(s[a]?.v)
  function* forms(wb){
    for(const [i,n] of (wb?.SheetNames||[]).entries()){
      const s=wb.Sheets?.[n]
      if(!s||wb.Workbook?.Sheets?.[i]?.Hidden||/테스트|샘플|예시|견본|연습|test|sample/i.test(n))continue
      const dates=Object.keys(s).filter(a=>/^A[1-9]\d*$/.test(a)&&/^작성일(?:자)?$/.test(text(s,a)))
        .map(a=>+a.slice(1)).sort((a,b)=>a-b)
      for(const [j,r] of dates.entries()){
        const title=text(s,'K'+(r-2))
        if(!/^(?:상가|지출)(?:품의서|결의서)$/.test(title))continue
        yield {s,r,title,end:Math.min(r+50,(dates[j+1]||Infinity)-3)}
      }
    }
  }
  const scan=wb=>!forms(wb).next().done
  const number=col=>[...col].reduce((n,c)=>n*26+c.charCodeAt(0)-64,0)
  const letter=n=>n<27?String.fromCharCode(n+64):'A'+String.fromCharCode(n-26+64)
  // The total may point to a subtotal several rows above. Recheck the local
  // arithmetic and its cached value. Do not follow links or another form.
  function reader({s,r,end}){
    const memo=new Map()
    function read(addr,depth=0){
      const row=Number(addr.match(/\d+$/)?.[0])
      if(!row||row<r||row>end||depth>12)return NaN
      if(memo.has(addr))return memo.get(addr)
      const c=s[addr]
      if(!c||c.t==='z'&&!c.f)return 0
      if(c.F||c.t!=='n'||!Number.isSafeInteger(c.v))return NaN
      if(!c.f)return c.v
      memo.set(addr,NaN)
      const f=clean(c.f).toUpperCase().replaceAll('$','')
      const range=f.match(/^SUM\(([A-Z]{1,2})(\d+):([A-Z]{1,2})(\d+)\)$/)
      let total=0
      if(range){
        const x=number(range[1]),y=number(range[3]),lo=+range[2],hi=+range[4]
        if(x>y||y>52||lo>hi||lo<r||hi>end)return NaN
        for(let i=lo;i<=hi;i++)for(let j=x;j<=y;j++)total+=read(letter(j)+i,depth+1)
      }else if(f.length<260&&/^[+-]?(?:[A-Z]{1,2})?\d+(?:[-+](?:[A-Z]{1,2})?\d+)*$/.test(f)){
        for(const [,sign,term] of f.matchAll(/([+-]?)((?:[A-Z]{1,2})?\d+)/g)){
          const n=/^[A-Z]/.test(term)?read(term,depth+1):Number(term)
          total+=sign==='-'?-n:n
        }
      }else return NaN
      if(total!==c.v)return NaN
      memo.set(addr,total)
      return total
    }
    return read
  }
  function details(form){
    const {s,r,end,title}=form,read=reader(form)
    const payments=[],totals=[],words=new Set()
    for(let row=r+1;row<=end;row++){
      // Compare only labelled subjects. Bank references, employee names and
      // incidental notes elsewhere in the document are not payment evidence.
      if(/^(?:제목|건명|지출내역|거래처|지급처)$/.test(text(s,'A'+row))){
        const word=purpose(s['F'+row]?.v)
        if(word)words.add(word)
      }
      const labels=[...'ABCDEF'].map(c=>text(s,c+row).replace(/^\d+[.)]/,'').replace(/[:()원]/g,''))
      const pay=labels.find(t=>/^(?:총)?(?:납부|지급|지출|부과)금액(?:\d+|\d{1,3}(?:,\d{3})+)?$/.test(t))
      const payment=!!pay
      if(!payment&&!labels.some(t=>/^(?:합계|총계|총합계)$/.test(t)))continue
      const nums=[]
      const inline=pay?.match(/금액([\d,]+)$/)
      if(inline)nums.push(Number(inline[1].replaceAll(',','')))
      for(let j=7;j<=34;j++){
        const a=letter(j)+row
        if(s[a]?.t==='n'||s[a]?.t==='e'||s[a]?.f)nums.push(read(a))
      }
      // Utility sheets have several parallel totals (usage and charges).
      // Only the final payment formula identifies which subtotal to follow.
      if(nums.length)(payment?payments:totals).push(nums.length===1?nums[0]:null)
    }
    // A charge assessed to tenants is not an outgoing bank transaction.
    const amount=payments.length===1?payments[0]:!payments.length&&totals.length===1?totals[0]:NaN
    const conflict=totals.length===1&&totals[0]!==null&&payments.length===1&&totals[0]!==amount
    const valid=Number.isSafeInteger(amount)&&amount>0&&!conflict
    return {amount,valid,words,outgoing:title.startsWith('지출')}
  }
  function purpose(v){
    const t=DaySales.vendor(v).replace(/(?:지급|납부|지출)(?:의?건)?$/,'')
    return t.length>=2&&/[가-힣A-Z]/.test(t)&&!/^(?:기타|대금|지급|출금|이체|현금|계좌|금액|비용|내역)$/.test(t)?t:''
  }
  function check(wb,ledger,day,g){
    if(![1,3].includes(g)||!day||DaySales.date(day,wb)!==day)return null
    const notes=[],issues=[],items=[]
    const out={recognized:false,active:false,count:0,matched:0,notes,issues}
    for(const form of forms(wb)){
      out.recognized=true
      if(DaySales.date(form.s['F'+form.r]?.v,wb)!==day)continue
      items.push(details(form))
    }
    if(!out.recognized)return null
    out.count=items.length
    out.active=items.length>0
    if(!items.length){notes.push('선택일에 작성된 지출 품의·결의서가 없습니다.');return out}
    notes.push('작성일과 실제 출금일은 다를 수 있습니다. 결재 완료 여부와 출금일은 별도로 확인하세요.')
    const verified=items.filter(t=>t.valid).length
    if(verified)notes.push('총액 확인 '+verified+'건')
    if(verified<items.length)issues.push('지출 총액 또는 합계 수식을 확인할 문서 '+(items.length-verified)+'건')
    const entries=DaySales.postings(ledger,day,g)
    if(!entries){issues.push('해당 월 경리일보의 사업장 및 지출내역을 확인하세요.');return out}
    const paid=entries.filter(e=>e.type==='매입'),matches=[],used=new Map()
    for(const item of items){
      if(!item.valid)continue
      const hits=item.outgoing?paid.filter(e=>e.amount===item.amount&&e.names.some(v=>item.words.has(purpose(v)))):[]
      for(const hit of hits)used.set(hit,(used.get(hit)||0)+1)
      matches.push(hits)
    }
    for(const hits of matches)if(hits.length===1&&used.get(hits[0])===1)out.matched++
    if(out.matched<verified)issues.push('같은 날 지출과 제목·총액을 일대일로 대조하지 못한 문서 '+(verified-out.matched)+'건 · 출금일과 분할 지급 여부를 확인하세요.')
    return out
  }
  self.DayApproval={scan,check}
})()
