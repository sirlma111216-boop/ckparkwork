// Compare local tax vouchers with actual cash postings. Names and amounts are
// used only for matching in this worker, never included in the returned notes.
;(()=>{
  'use strict'
  const clean=v=>String(v??'').normalize('NFKC').replace(/\s+/g,'')
  const text=(s,a)=>clean(s[a]?.v)
  const vendor=v=>clean(v).toUpperCase().replace(/^(?:주식회사|\(주\))|(?:주식회사|\(주\))$/g,'')
  function date(v,wb){
    if(typeof v==='number'&&v>0&&v<100000){
      const serial=Math.floor(v)+(wb?.Workbook?.WBProps?.date1904?1462:0)
      return new Date((serial-25569)*86400000).toISOString().slice(0,10)
    }
    const raw=clean(String(v??'').trim().replace(/(?:T|\s+)\d\d?:\d\d(?::\d\d(?:\.\d+)?)?Z?$/,''))
    const m=raw.match(/^(\d{4})[.년/-](\d\d?)[.월/-](\d\d?)(?:일|\.)?$/)||raw.match(/^(\d{4})(\d\d)(\d\d)$/)
    const d=m&&m[1]+'-'+m[2].padStart(2,'0')+'-'+m[3].padStart(2,'0')
    return d&&Number.isFinite(Date.parse(d))&&new Date(d).toISOString().slice(0,10)===d?d:''
  }
  function money(c){
    if(!c||c.t==='e'||c.t==='b'||c.F||c.f&&/[\[\]!]/.test(c.f))return null
    const t=String(c.v??'').trim()
    if(!/^[+-]?(?:\d+|\d{1,3}(?:,\d{3})+)$/.test(t))return null
    const n=Number(t.replaceAll(',',''))
    return Number.isSafeInteger(n)?n:null
  }
  const sheets=wb=>(wb?.SheetNames||[]).filter((n,i)=>wb.Sheets[n]&&!wb.Workbook?.Sheets?.[i]?.Hidden&&
    !/테스트|샘플|예시|견본|연습|test|sample/i.test(n))
  const tables=wb=>sheets(wb).map(n=>wb.Sheets[n]).filter(s=>
    text(s,'A1')==='구분'&&text(s,'B1')==='전표일자'&&text(s,'D1')==='거래처'&&
    text(s,'G1')==='공급가액'&&text(s,'H1')==='부가세'&&text(s,'I1')==='합계')
  const scan=wb=>tables(wb).length>0
  function postings(wb,day,g){
    const tabs=sheets(wb).filter(n=>{
      const m=clean(n).match(/^(\d{4})[.년/-](\d\d?)월?$/)
      return m&&m[1]+'-'+m[2].padStart(2,'0')===day.slice(0,7)
    })
    if(tabs.length!==1)return
    const s=wb.Sheets[tabs[0]],title=text(s,'A2')
    if(text(s,'K6')!=='수입'||text(s,'O6')!=='지출'||(g===1?/아키디[컬칼]/:/상가/).test(title))return
    const blocks=[]
    for(let i=14;i<=350;i++){
      const m=clean(s['S'+i]?.f).replaceAll('$','').toUpperCase().match(/^SUM\(S(\d+):[SV](\d+)\)$/)
      if(!m||+m[1]<14||+m[1]>+m[2]||+m[2]>=i)continue
      const first=+m[1]
      if(text(s,'C'+(first-1))!=='날짜'||text(s,'S'+(first-1))!=='금액')continue
      blocks.push({first,last:+m[2],end:i})
    }
    if(blocks.length!==2||blocks[0].end>=blocks[1].first)return
    const list=[]
    for(const [i,{first,last}] of blocks.entries()){
      if(!text(s,'A'+(first-2)).includes(i?'지출':'수입'))return
      for(let r=first;r<=last;r++){
        if(date(s['C'+r]?.v,wb)!==day)continue
        if(['G','K'].some(c=>/예금대체|계좌대체|통장대체|계좌간(?:대체|이체)|내부이체|은행.*대체|(?:→|->).+대체$|^대체$/.test(text(s,c+r))))continue
        if(s['S'+r]?.f||s['S'+r]?.F)continue
        const amount=money(s['S'+r])
        if(amount==null||!amount)continue
        list.push({type:i?'매입':'매출',amount,names:['K','W'].map(c=>vendor(s[c+r]?.v))})
      }
    }
    return list
  }
  function check(wb,ledgerWb,day,g){
    const books=tables(wb)
    if(!books.length||![1,3].includes(g)||!day||date(day,wb)!==day)return null
    const issues=[],notes=[],entries=[]
    const out={recognized:true,active:false,count:0,matched:0,issues,notes}
    let invalid=0
    for(const s of books)for(const a of Object.keys(s)){
      // Only dated vouchers are eligible. The original export repeats each
      // month's totals as 합계, 월계, 분기누계, 반기누계 and 누계.
      if(!/^B[1-9]\d*$/.test(a)||date(s[a]?.v,wb)!==day)continue
      out.count++
      const r=a.slice(1),type=text(s,'A'+r),name=vendor(s['D'+r]?.v)
      const [supply,tax,amount]=[...'GHI'].map(c=>money(s[c+r]))
      const valid=[supply,tax,amount].every(Number.isSafeInteger)&&supply+tax===amount
      if(!valid)invalid++
      entries.push({type,name,amount,valid})
    }
    out.active=out.count>0
    if(!out.active){notes.push('선택일에 발행된 매입·매출 전표가 없습니다.');return out}
    notes.push('전표일과 실제 결제일은 다를 수 있습니다. 미대응 전표는 입출금일을 확인하세요.')
    if(invalid)issues.push('공급가액과 부가세의 합계가 다르거나 금액이 비어 있는 전표 '+invalid+'건')
    else notes.push('공급가액과 부가세 합계 '+out.count+'건 일치')
    const ledger=postings(ledgerWb,day,g)
    if(!ledger){issues.push('해당 월 경리일보의 사업장과 수입·지출 범위를 확인하세요.');return out}
    const used=new Map(),candidates=[]
    let unknown=0,missing=0,ambiguous=0
    for(const row of entries){
      if(!row.valid)continue
      if(!['매입','매출'].includes(row.type)||!row.name||/^[-.0]+$/.test(row.name)){unknown++;continue}
      const hits=ledger.filter(e=>row.type===e.type&&row.amount===e.amount&&e.names.includes(row.name))
      for(const hit of hits)used.set(hit,(used.get(hit)||0)+1)
      candidates.push(hits)
    }
    for(const hits of candidates){
      if(!hits.length)missing++
      else if(hits.length!==1||used.get(hits[0])!==1)ambiguous++
      else out.matched++
    }
    if(unknown)issues.push('매입·매출 구분이나 거래처를 확인할 전표 '+unknown+'건')
    if(missing)issues.push('같은 날 거래 방향·거래처·금액이 모두 일치하는 경리일보 내역을 찾지 못한 전표 '+missing+'건')
    if(ambiguous)issues.push('같은 조건의 거래가 중복되어 일대일 대조가 필요한 전표 '+ambiguous+'건')
    if(out.matched)notes.push('경리일보 날짜·거래 방향·거래처·금액 일치 '+out.matched+'건')
    return out
  }
  self.DaySales={scan,check,date,postings,vendor}
})()
