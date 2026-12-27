// Historical books are navigated in place. Their totals identify the original
// entry rows; an inferred layout must never enable rollover or linked writes.
;(()=>{
  'use strict'
  function detect({ws,model,kind,first,last,value,block,groups}){
    if(!['ledger','report','monthly','card'].includes(kind)||model.copyTo||!ws||ws['!protect'])return groups
    const top=Math.min(last,400)
    function span(c,r){
      const m=String(ws[c+r]?.f||'').toUpperCase().replace(/[\s$]/g,'').match(/^SUM\(([A-Z]+)(\d+):([A-Z]+)(\d+)\)$/)
      return m&&m[1]===c&&+m[2]>=first&&+m[4]>=+m[2]&&+m[4]<r?{start:+m[2],end:+m[4],right:m[3]}:null
    }
    function addRows(title,start,end,cols,key,date,focus){
      const add=block(title,date)
      for(let j=start;j<=end;j++){
        if(cols.some(c=>/^(?:합계|총계|계|소계|누계|예금수입계|예금지출계|예금대체계)$/.test(value(c,j))))continue
        add(j,cols,[key],focus||key)
      }
    }
    if(kind==='ledger'){
      // A binder label may contain "경리일보" as a title. Follow the actual
      // vertical merged print fields, not the workbook's assigned category.
      if(value('A',1)==='관리번호'&&value('A',17)==='보존기간'&&value('A',33)==='제목'){
        const starts=new Map()
        for(const m of ws['!merges']||[]){
          if(m.s.c===m.e.c||m.s.r===m.e.r)continue
          const c=XLSX.utils.encode_col(m.s.c)
          if(!starts.has(c))starts.set(c,new Set())
          starts.get(c).add(m.s.r+1)
        }
        for(const [c,anchors] of starts){
          if(value(c,1)!=='관리번호'||value(c,25)!=='분류번호'||value(c,33)!=='제목'||value(c,91)!=='부서명')continue
          const add=block('문서철 표지 · '+c+'열')
          for(const r of [5,13,21,29,37,95])if(anchors.has(r))add(r,[c],[c],c)
        }
        return groups
      }
      // Older daily files put amounts in F, newer ones in G. The monthly
      // ledger has a date in C and a merged S:V amount column.
      const headings=[]
      for(let r=first;r<top;r++){
        const match=value('A',r).match(/^(?:\d+[.)]?)?(수입|지출)내역$/)
        if(match)headings.push({r,title:match[1]})
      }
      for(const [i,{r,title}] of headings.entries()){
        const h=r+1,end=headings[i+1]?.r||top+1
        const c=['F','G','S'].find(col=>value(col,h)==='금액')
        if(!c||value('A',h)!=='구분')continue
        const month=c==='S'
        if(month?value('C',h)!=='날짜'||value('K',h)!=='내역':!['내역','계정과목','내용'].includes(value('B',h)))continue
        const inputs=month?'ACGKSW':c==='F'?'BFG':value('B',h)==='계정과목'?'ABDEGHJ':'ABDGH'
        let subtotal=0
        for(let j=h+2;j<end;j++){
          const rows=span(c,j)
          if(!rows||rows.start<=h||rows.right!==c&&!(month&&rows.right==='V'))continue
          if(!subtotal&&rows.start===h+1){
            addRows(title+'내역',rows.start,rows.end,[...inputs],c,month?'C':undefined)
            subtotal=j
          }else if(subtotal&&rows.start>subtotal&&/대체|이체/.test(value('B',j)+value('A',j))){
            addRows('예금대체 '+(title==='수입'?'입금':'출금'),rows.start,rows.end,['B',c],c)
            break
          }
        }
      }
      return groups
    }
    if(kind==='report'){
      // Some years have no card table. Match each block independently.
      for(let h=first;h<top;h++){
        if(value('B',h)==='구분'&&value('C',h)==='부서'&&value('D',h)==='성명'){
          for(const m of ws['!merges']||[]){
            const start=m.s.r+1,end=m.e.r+1
            if(m.s.c!==1||m.e.c!==1||start<=h||end>Math.min(top,h+120))continue
            const title=value('B',start)
            if(!/^(?:당일휴가|익일휴가|입사자|퇴사자)$/.test(title))continue
            if(groups.some(g=>g.rows.includes(start)))continue
            addRows(title,start,end,[...(/휴가/.test(title)?'CDEF':'CDE')],'D')
          }
        }
        if(value('B',h)==='구분'&&/^(?:내용|내역)$/.test(value('C',h))&&value('B',h+1)==='수입'){
          let next=h+1
          for(let j=h+2;j<=top;j++){
            const s=span('D',j)
            if(!s||s.right!=='D'||s.start!==next||!/(합계|총계|소계|^계$)/.test(value('C',j)))continue
            if(!['수입','지출'].includes(value('B',next)))break
            addRows(value('B',next),next,s.end,['C','D','E'],'D')
            if(value('B',next)==='지출')break
            next=j+1
          }
        }
        if(value('B',h)==='사용내역'&&value('E',h)==='금액'){
          for(let j=h+2;j<=top;j++){
            const s=span('E',j)
            if(s?.start!==h+1||s.right!=='E')continue
            addRows('사용내역',s.start,s.end,['B','D','E','F'],'E')
            break
          }
        }
      }
      return groups
    }
    // Some monthly folders contain earlier card statements. The figure
    // directly below "이번달결제금액" is the charge; 할인 and 잔액 are separate.
    if(value('B',1)==='사용일'&&value('C',1)==='사용가맹점'){
      const amount=['F','I'].find(c=>value(c,1)==='이번달결제금액')
      if(!amount)return groups
      const add=block('이번달 결제금액','B')
      for(let r=5;r<=last;r++){
        if(!value('B',r)||!value('C',r)||!/^[-+]?\d[\d,]*(?:\.\d+)?$/.test(value(amount,r)))continue
        add(r,['C',amount],[amount],amount)
      }
      return groups
    }
    if(kind==='card')return groups
    // One income and one expense line across twelve count / amount pairs.
    if(value('A',3)==='수입'&&value('A',4)==='지출'&&value('Z',1)==='합계'){
      const months=[...'BDFHJLNPRTVX']
      if(months.every(c=>value(c,2)==='간병인수'&&value(String.fromCharCode(c.charCodeAt(0)+1),2)==='금액')){
        for(const c of months){
          const amount=String.fromCharCode(c.charCodeAt(0)+1)
          const header=value(c,1)
          const add=block((/^\d\d?월$/.test(header)?header:c+'열')+' · 간병인수·금액')
          for(const r of [3,4])add(r,[c,amount],[c,amount],amount)
        }
      }
      return groups
    }
    // Old insurance receipts contain shortened or inconsistent column
    // sums. Only offer recorded amounts, never suggest empty posting rows.
    if(value('A',3)==='일자'&&value('B',3)==='의보'&&value('C',3)==='보호'&&
       value('D',3)==='자보'&&value('E',3)==='산재'&&value('F',3)==='기타'){
      const add=block('의보·보호·자보·산재·기타','A')
      for(let r=4;r<=top;r++){
        if(/^(합계|총계)$/.test(value('A',r)))break
        const cols=[...'BCDEF'].filter(c=>Number.isFinite(ws[c+r]?.v))
        if(cols.length)add(r,cols,cols,cols[0])
      }
      return groups
    }
    // Monthly income is a date matrix. Only columns independently summed
    // in its own total are usable; adjacent text and other summaries stay out.
    for(let h=first;h<=Math.min(10,last);h++){
      if(value('B',h)==='지출일'&&value('C',h)==='거래처'&&value('E',h)==='금액'){
        const cols=[...(value('F',h)==='계정과목'?'BCDEF':'BCDE')]
        for(let j=h+2;j<=last;j++){
          const s=span('E',j)
          if(s?.start!==h+1||s.right!=='E')continue
          addRows('지출내역',s.start,s.end,cols,'E','B')
          return groups
        }
      }
      if(!['일자','입금일'].includes(value('A',h)))continue
      for(let j=h+2;j<=top;j++){
        if(!/^(?:총계|합계)$/.test(value('A',j)))continue
        const cols=[...'BCDEFGHIJKLMNOPQRSTUV'].filter(c=>{
          const s=span(c,j)
          return s?.right===c&&s.start<=h+3&&s.start>h&&s.end===j-1
        })
        if(cols.length<2)continue
        const start=Math.max(...cols.map(c=>span(c,j).start))
        const byOffset=new Map()
        let offset=10
        for(let r=start;r<j;r++){
          if(value('A',r))offset=0
          else offset++
          if(offset>3)continue
          if(!byOffset.has(offset))byOffset.set(offset,block('수입내역','A',-offset))
          byOffset.get(offset)(r,cols,cols,cols[0])
        }
        return groups
      }
    }
    return groups
  }
  self.BookBlocks={detect}
})()
