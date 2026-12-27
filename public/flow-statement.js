// Read-only hospital ledger reconciliation. Account identifiers never become
// part of the result exchanged between the local reader and the calendar.
;(()=>{
  'use strict'
  const evidence=new WeakMap()
  const integer=Number.isSafeInteger
  const clean=v=>String(v??'').normalize('NFKC').replace(/\s+/g,'')
  const balanceIssue='기초 잔액과 수입·지출을 반영한 마감 잔액 불일치'
  const accountIssue='계좌별 기초 잔액 합계 불일치'
  function ledger(s,rec,r){
    const text=a=>clean(s[a]?.v)
    const formula=a=>clean(s[a]?.f).toUpperCase().replace(/\$/g,'')
    const money=(a,optional=false)=>{
      const c=s[a]
      if(optional&&!c?.f&&!c?.F&&(c?.v==null||c.v===''))return 0
      return c?.t==='n'&&integer(c.v)?c.v:NaN
    }
    const subtotal=r-1
    if(!integer(r)||r<8||r>100||!/^현금/.test(text('A5'))||
       !/예금계/.test(text('A'+subtotal))||!/가용현금|가용자금/.test(text('A'+r))||
       ![rec.income,rec.expense,rec.opening,rec.closing].every(integer))return
    if(formula('G'+subtotal)!=='SUM(G6:G'+(subtotal-1)+')'||
       !['G5+G'+subtotal,'G'+subtotal+'+G5'].includes(formula('G'+r)))return
    const accounts=new Map()
    let opening=0,closing=0,income=0,expense=0
    for(let i=5;i<subtotal;i++){
      const label=text('A'+i)
      if(!label||accounts.has(label)||s['A'+i]?.t!=='s')return
      const a=money('D'+i),b=money('E'+i,true),c=money('F'+i,true),d=money('G'+i)
      if(![a,b,c,d,a+b,a+b-c].every(integer)||a+b-c!==d)return
      if(!['D'+i+'+E'+i+'-F'+i,'D'+i+'-F'+i+'+E'+i].includes(formula('G'+i)))return
      accounts.set(label,{a,d})
      opening+=a;income+=b;expense+=c;closing+=d
      if(![opening,income,expense,closing].every(integer))return
    }
    // Account totals include transfers, while operating income and expenses do not.
    if(closing!==rec.closing||money('G'+r)!==closing||money('G'+subtotal)!==closing-money('G5')||
       money('E'+r)!==income||money('F'+r)!==expense||income-rec.income!==expense-rec.expense||
       opening+rec.income-rec.expense!==closing)return
    const literal=['D'+subtotal,'D'+r].every(a=>!s[a]?.f&&!s[a]?.F)&&
      rec.opening===money('D'+r)&&rec.opening===money('D5')+money('D'+subtotal)
    evidence.set(rec,{accounts,opening,literal})
  }
  function carry(prev,cur){
    const prior=evidence.get(prev),now=evidence.get(cur)
    if(!prior||!now||!now.literal||cur.opening===now.opening||prev.closing!==now.opening||
       !cur.issues.includes(balanceIssue)||!cur.issues.includes(accountIssue))return false
    // No correction for a gap in the chain, a new account or a compensating
    // mismatch between two individual account balances.
    const gap=(Date.parse(cur.date)-Date.parse(prev.date))/86400000
    if(!integer(gap)||gap<1||gap>7||now.accounts.size!==prior.accounts.size)return false
    if([prev,cur].some(t=>t.issues.some(v=>v!==balanceIssue&&v!==accountIssue)))return false
    for(const [name,{a}] of now.accounts)if(prior.accounts.get(name)?.d!==a)return false
    cur.opening=now.opening
    cur.issues=cur.issues.filter(v=>v!==balanceIssue&&v!==accountIssue)
    ;(cur.advice??=[]).push('원본 기초 잔액 합계 불일치 · 계좌별 전일 마감과 당일 입출금을 확인해 대조용 기초 잔액을 다시 계산했습니다.')
    return true
  }
  self.FlowStatement={ledger,carry}
})()
