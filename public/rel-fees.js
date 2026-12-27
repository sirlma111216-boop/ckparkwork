// Management fees. Detect the particular form and period before resolving a
// cell. Only exact fields are reversible; calculated rates always flow out.
;(()=>{
  'use strict'
  const routes={feeTotal:['feeDetail','feeTotal'],feeDetail:['feeTotal'],other:['feeTotal','feeDetail']}
  const norm=x=>String(x??'').normalize('NFKC').replace(/\s/g,'')
  const file=x=>String(x.path||x.name||'').replaceAll('\\','/').normalize('NFC').toLowerCase()
  const folder=x=>file(x).split('/').slice(0,-1).join('/')
  const hospital=x=>/병원/.test(file(x).split('/').pop())
  const ymOf=s=>{
    const m=norm(s).match(/((?:19|20|21)\d\d)년(\d{1,2})월/)
    return m&&+m[2]>0&&+m[2]<=12?m[1]+'-'+m[2].padStart(2,'0'):''
  }
  const next=ym=>{
    if(!/^\d{4}-(?:0[1-9]|1[012])$/.test(ym))return ''
    return new Date(Date.UTC(+ym.slice(0,4),+ym.slice(5),1)).toISOString().slice(0,7)
  }
  function accept(s,t){
    if(s.g!==t.g||!routes[s.k]?.includes(t.k)||(s.id&&s.id===t.id))return false
    if(s.k==='feeTotal'&&t.k==='feeTotal')
      return !!s.ym&&t.ym===next(s.ym)&&hospital(s)===hospital(t)
    if(folder(s)!==folder(t))return false
    if(s.k==='other')return /전기.*(?:사용량|검침)|검침.*전기/.test(norm(file(s).split('/').pop()))
    return !!s.ym&&s.ym===t.ym
  }
  function inspect(wb,sheet,k){
    const ws=wb.Sheets[sheet]
    if(!ws||ws['!protect']||wb.Workbook?.Sheets?.[wb.SheetNames.indexOf(sheet)]?.Hidden)return
    const v=a=>norm(ws[a]?.v)
    const find=(c,re,first=1,last=145)=>{
      for(let r=first;r<=last;r++)if(re.test(v(c+r)))return r
    }
    if(k==='other'){
      const ym=ymOf(v('A1'))
      if(!ym||!/전기사용량/.test(v('A1'))||!/당월검침/.test(v('B3'))||!/전월검침/.test(v('C3'))||!/사용량/.test(v('H3')))return
      const sum=find('A',/상가합계/,6,42)
      if(sum&&/공용/.test(v('A'+(sum+1)))&&/일반/.test(v('A'+(sum+2)))&&/정화조/.test(v('A'+(sum+3))))return {sheet,ws,v,find,ym,sum}
      return
    }
    if(k==='feeTotal'){
      const h=find('S',/^금월부과액$/,1,9)
      if(!h||v('M'+h)!=='전월부과액'||!/일반관리비/.test(v('D'+(h+1))))return
      const ym=ymOf(v('A'+(h-1))),sum=find('A',/^합계$/,h+4,h+34)
      if(!ym||!sum||ws['A'+(h-1)]?.f)return
      const elec=find('A',/^(?:점포)?\(?전용\)?전기사용량/,sum+1,86),water=find('A',/^(?:점포)?\(?전용\)?수도사용량/,sum+1,99)
      if(!elec||!water||!/공용전기/.test(v('A'+(elec+1)))||!/공용수도/.test(v('A'+(water+1))))return
      const range=v('A'+(elec-3))
      const dates=[...range.matchAll(/(\d{4})[년./-](\d\d?)[월./-](\d\d?)/g)]
      if(dates.length!==2||!dates.every(d=>{
        const dt=new Date(Date.UTC(+d[1],+d[2]-1,+d[3]))
        return dt.getUTCMonth()+1===+d[2]&&dt.getUTCDate()===+d[3]
      }))return
      const [a,b]=dates,stamp=m=>Date.UTC(+m[1],+m[2]-1,+m[3])
      if(b[1]+'-'+b[2].padStart(2,'0')!==ym)return
      // Historical meters used the 18th–17th interval. Do not confuse
      // interrupted occupancy, special settlements or malformed periods.
      if(!(+a[3]===1&&a[1]===b[1]&&+a[2]===+b[2]&&+b[3]===new Date(Date.UTC(+b[1],+b[2],0)).getUTCDate())&&
        !(+a[3]===18&&+b[3]===17&&[27,28,29,30].includes((stamp(b)-stamp(a))/86400000)))return
      const fund=find('A',/전력기금/,elec+2,elec+4)
      const prices=find('A',/공용전기.*단가/,elec+4,elec+10)
      const area=find('A',/일반관리비.*단가/,sum+1,elec-1)
      return {sheet,ws,v,find,ym,h,sum,elec,water,fund,prices,area}
    }
    if(k==='feeDetail'){
      const h=find('A',/^호(수|실)$/,1,9)
      if(!h||!/면적|평수/.test(v('C'+h))||!/전기.*사용량/.test(v('D'+h))||!/수도.*사용량/.test(v('E'+h)))return
      const sum=find('A',/^소계$/,h+3,h+64),range=v('A3')
      const dates=[...range.matchAll(/(\d{4})[년./-](\d\d?)[월./-](\d\d?)/g)]
      if(!sum||ws.A3?.f||dates.length!==2||!Array.from({length:sum-h-1},(_,i)=>ws['C'+(h+i+1)]).some(c=>c?.t==='n'&&!c.f&&!c.F))return
      const [a,b]=dates,ym=a[1]+'-'+a[2].padStart(2,'0')
      if(a[1]!==b[1]||+a[2]!==+b[2]||+a[2]<1||+a[2]>12||+a[3]!==1||+b[3]!==new Date(Date.UTC(+b[1],+b[2],0)).getUTCDate())return
      const title=v('A1').match(/(\d\d?)월/)
      if(title&&+title[1]!==+a[2])return
      const elec=find('B',/^(?:점포)?\(?전용\)?전기사용량/,sum+1,sum+30),water=find('B',/^(?:점포)?\(?전용\)?수도사용량/,sum+1,sum+44)
      const unit=find('F',/^일반관리비.*단가$/,sum+1,sum+15)
      if(!elec&&!unit)return
      return {sheet,ws,v,find,ym,h,sum,elec,water,unit}
    }
  }
  function sheets(book,k=book.k){
    return book.wb.SheetNames.map(n=>inspect(book.wb,n,k)).filter(Boolean)
  }
  function period({source,changes=[],ym}){
    const forms=sheets(source).filter(s=>!changes.length||changes.some(e=>e.sheet===s.sheet))
    return forms.length===1?forms[0].ym:ym
  }
  function categories(s){
    const entries=new Map()
    for(let r=s.h+1;r<s.sum;r++){
      const key=s.v('F'+r)||s.v('D'+r)
      if(!key||!/[가-힣]/.test(key))continue
      entries.set(key,entries.has(key)?0:r)
    }
    return entries
  }
  function detailLinks(t,d,add){
    const {elec:e,water:w,prices:p,fund:f}=t
    const rate=(a,b,label)=>add(a,b,label,2,false)
    const direct=(a,b,label)=>add(a,b,label,null,true)
    const u=d.unit,month=categories(t)
    const byLabel=(re,col,row,label)=>{
      const entries=[...month].filter(([k,v])=>re.test(k)&&v)
      if(entries.length===1)add('S'+entries[0][1],col+row,label,null,false,true)
    }
    if(d.elec&&d.water&&/공용전기/.test(d.v('B'+(d.elec+1)))&&/공용수도/.test(d.v('B'+(d.water+1)))){
      const a=d.elec,b=d.water
      direct('G'+e,'G'+a,'전용 전기 사용량')
      direct('G'+(e+1),'G'+(a+1),'공용 전기 사용량')
      if(p&&/전용.*전기.*단가/.test(d.v('B'+(a+3))))rate('M'+(p-1),'F'+(a+4),'전용 전기 단가')
      if(p&&/공용.*전기.*단가/.test(d.v('B'+(a+5))))rate('S'+(p+1),'F'+(a+6),'공용 전기 단가')
      if(f&&/전력기금/.test(d.v('B'+(a+7))))rate('AB'+f,'F'+(a+8),'전력기금 단가')
      if(t.area&&d.v('H'+(a-8))==='전체면적'){
        direct('I'+(t.area+1),'I'+(a-8),'부과 면적')
        rate('O'+(t.area+1),'D'+(a-8),'일반관리비 단가')
      }
      for(const j of [0,1]){
        add('G'+(w+j),'F'+(b+j),(j?'공용':'전용')+' 수도 사용량',0)
        add('L'+(w+j),'G'+(b+j),(j?'공용':'전용')+' 수도료')
      }
      if(/총사용량/.test(d.v('B'+(b-1))))direct('L'+(w-1),'G'+(b-1),'수도 고지 금액')
      if(/전용단가/.test(d.v('U'+(b-2)))&&/단가/.test(d.v('L'+(b-1))))rate('AB'+(w-1),'Q'+(b-1),'수도 단가')
      const phone=t.find('B',/전화.*발생/,w+1,130),tel=d.find('A',/전화/,b+1,b+9)
      if(phone&&tel)rate('AB'+(phone+2),'E'+(tel+1),'전화비 단가')
      const safety=t.find('M',/방화관리/,w+1,110)
      const reserve=t.find('A',/장기수선.*발생/,t.sum+1,e-1)
      const shops=[]
      for(let r=d.h+3;r<d.sum;r+=2)if(d.v('B'+r)&&d.ws['C'+r]?.t==='n')shops.push(r)
      if(shops.length===2&&shops[0]===8&&shops[1]===10&&d.sum===12&&/총납부/.test(d.v('AA5'))){
        if(reserve&&/장기수선/.test(d.v('L6'))){
          direct('M'+(reserve+2),'C8','첫 점포 부과면적')
          add('G'+(reserve+2),'L8','첫 점포 장기수선충당금')
        }
        if(safety&&/전기/.test(t.v('S'+safety))&&/방화/.test(d.v('H6'))&&/전기/.test(d.v('I6'))){
          for(const [j,r] of shops.entries()){
            add('M'+(safety+1+j),'H'+r,'방화관리자 선임료')
            add('S'+(safety+1+j),'I'+r,'전기안전관리자 선임료')
          }
        }
        if(/관리직/.test(d.v('G6')))byLabel(/관리직/,'G',10,'관리직 등')
        if(/청소/.test(d.v('J6')))byLabel(/^청소/,'J',10,'청소비')
        if(/공용부/.test(d.v('M6')))byLabel(/공용부/,'M',10,'공용부 관리비')
        if(/수신료/.test(d.v('X6')))byLabel(/수신료/,'X',10,'TV 수신료')
      }
    }else if(u){
      // In the older, horizontal forms the power and water rate columns
      // move whenever an optional charge is present. Confirm both headers
      // and require the prior numeric value to match before any update.
      const legacy=(a,b,label)=>add(a,b,label,2,false,true)
      if(t.area)legacy('O'+(t.area+1),'F'+(u+1),'일반관리비 단가')
      if(/청소/.test(d.v('J'+u)))byLabel(/^청소/,'J',u+1,'청소비')
      if(/관리/.test(d.v('G'+u)))byLabel(/관리직|시설및방범/,'G',u+1,'관리직 등')
      for(const c of 'MNOPQRSTUVW'){
        const top=d.v(c+(u-1)),col=d.v(c+u)
        if(/전기요금/.test(top)&&/전용.*단가/.test(col)&&p){
          legacy('M'+(p-1),c+(u+1),'전용 전기 단가')
          for(const j of [2,3])if(/공용.*단가/.test(d.v(c+(u+j-1))))legacy('S'+(p+1),c+(u+j),'공용 전기 단가')
        }
        if(/수도/.test(top)&&/전용.*단가/.test(col))legacy('AB'+(w-1),c+(u+1),'수도 단가')
        if(/전력기금.*단가/.test(top)&&f)legacy('AB'+f,c+u,'전력기금 단가')
      }
    }
  }
  function plan({source:s,target:t,changes=[],ym}){
    const edits=[],issues=[]
    if(!accept(s,t)||!changes.length)return {edits}
    const a=sheets(s).filter(z=>changes.some(e=>e.sheet===z.sheet))
    if(a.length!==1)return {edits,issues:s.k==='other'?[]:['부과월·사용 기간 또는 원본 시트를 확인하세요.']}
    const src=a[0],carry=s.k==='feeTotal'&&t.k==='feeTotal'
    const month=carry?next(src.ym):src.ym
    if(src.ym!==ym||month!==t.ym||s.k!=='other'&&s.ym!==src.ym)return {edits}
    const b=sheets(t).filter(z=>z.ym===month)
    if(b.length!==1)return {edits,issues:['관리비 대상 시트 또는 부과 기간을 확인하세요.']}
    const dst=b[0],sheet=dst.sheet,local=changes.filter(c=>c.sheet===src.sheet)
    const evaluate=before=>SheetCalc.create(s.wb,{sheet:src.sheet,edits:local.map(c=>({...c,raw:before?c.before:c.raw}))})
    const old=evaluate(true),now=evaluate(false)
    const mapped=new Set()
    let matched=0
    function put(from,to,reason,digits=null,reversible=false,prior=false){
      if(mapped.has(to)||!src.ws[from]||src.ws[from].t==='e')return
      const cell=dst.ws[to]
      if(!cell||cell.f||cell.F||!['n','z'].includes(cell.t))return
      const allow=(ws,a)=>{
        const {r,c}=XLSX.utils.decode_cell(a)
        return !ws['!rows']?.[r]?.hidden&&!ws['!cols']?.[c]?.hidden&&!ws['!merges']?.some(m=>m.s.r<=r&&r<=m.e.r&&m.s.c<=c&&c<=m.e.c&&(m.s.c!==c||m.s.r!==r))
      }
      if(!allow(dst.ws,to)||!allow(src.ws,from))return
      const before=old(src.sheet,from),after=now(src.sheet,from)
      if(before.stale||after.stale||before.value===after.value)return
      const round=v=>digits==null||!Number.isFinite(v)?v:Math.sign(v)*Math.round(+Math.abs(v*10**digits).toPrecision(15))/10**digits
      const expected=round(before.value),raw=round(after.value)
      if(raw===expected||!Number.isFinite(raw)||raw<0)return
      if(prior&&(!Number.isFinite(expected)||cell.v!==expected))return
      matched++
      if(cell.v===raw)return
      mapped.add(to)
      edits.push({sheet,addr:to,raw,reason,...(Number.isFinite(expected)?{expected}:{})})
    }
    if(carry){
      const from=categories(src),to=categories(dst)
      for(const [label,r] of from){
        const out=to.get(label)
        if(r&&out)put('S'+r,'M'+out,'전월 부과액')
      }
    }else if(s.k==='other'){
      if(t.k==='feeTotal'){
        put('H'+(src.sum+2),'G'+dst.elec,'검침표 · 일반용 전기 사용량',null,false,true)
        put('H'+(src.sum+3),'G'+(dst.elec+1),'검침표 · 정화조 사용량',null,false,true)
      }else if(dst.unit){
        const shared=dst.find('F',/^공용/,dst.unit+1,dst.unit+6)
        const waste=dst.find('F',/^정화조/,dst.unit+6,dst.unit+15)
        if(shared)put('H'+(src.sum+1),'G'+shared,'검침표 · 공용 사용량',null,false,true)
        if(waste)put('H'+(src.sum+3),'G'+waste,'검침표 · 정화조 사용량',null,false,true)
      }
    }else if(s.k==='feeTotal')detailLinks(src,dst,put)
    else detailLinks(dst,src,(from,to,reason,digits,reversible)=>{
      if(reversible)put(to,from,reason)
    })
    return {edits,issues,matched,scope:carry?'전월 부과액':t.k==='feeTotal'&&s.k==='other'?(hospital(t)?'병원 총괄':'상가 총괄'):'관리비'}
  }
  self.RelFees={routes,accept,period,plan}
})()
