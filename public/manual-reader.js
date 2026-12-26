// Read only calendar and annual checkbox pairs. The separate payment table
// contains stage flags for the same work and must never become task rows.
;(()=>{
  'use strict'
  const boxCols='ACEGIKM',titleCols='BDFHJLN',weekdays='일월화수목금토'
  const compact=v=>String(v??'').normalize('NFKC').replace(/\s+/g,'')
  const pad=n=>String(n).padStart(2,'0')
  const daysIn=(y,m)=>new Date(Date.UTC(y,m,0)).getUTCDate()
  const date=(y,m,d)=>y+'-'+pad(m)+'-'+pad(d)
  const unsafe=c=>!c||c.f!=null||c.F!=null||c.t==='e'||c.s?.protection?.locked===true
  const literal=c=>unsafe(c)?undefined:c.v
  const dayNumber=(v,limit)=>Number.isInteger(v)&&v>=1&&v<=limit
  function unsafeBox(s,addr){
    const r=Number(addr.slice(1))-1,c=addr.charCodeAt(0)-65
    return s['!rows']?.[r]?.hidden||s['!cols']?.[c]?.hidden||
      s['!merges']?.some(m=>r>=m.s.r&&r<=m.e.r&&c>=m.s.c&&c<=m.e.c)
  }
  function read(wb){
    const rows=[],issues=new Set()
    const invalid='양식이나 날짜를 확인할 수 없는 구역은 제외했습니다.'
    const blocked='수식, 잠금 또는 체크 표시를 확인할 수 없는 항목은 제외했습니다.'
    const names=Array.isArray(wb?.SheetNames)?wb.SheetNames:[]
    for(const [index,sheet] of names.entries()){
      const s=wb.Sheets?.[sheet]
      if(!s||wb.Workbook?.Sheets?.[index]?.Hidden)continue
      const header=compact(s.A1?.v)
      const annual=header.includes('연간업무')
      const periods=[...header.matchAll(/(?:^|\D)(\d{4})년(\d{1,2})월/g)]
      if(!annual&&!periods.length)continue
      if(s['!protect']||unsafe(s.A1)){
        issues.add(blocked)
        continue
      }
      function add(addr,label,y,m,d,kind='task'){
        const box=s[addr],cell=s[label],mark=box?.v
        if(!compact(cell?.v)&&!cell?.f&&!cell?.F)return
        if(unsafe(box)||unsafe(cell)||typeof cell.v!=='string'||!['☑','□'].includes(mark)||unsafeBox(s,addr)){
          issues.add(blocked)
          return
        }
        let title=cell.v.trim(),raw=date(y,m,d)
        if(kind==='task'){
          // A date prefix is the original deadline, even on a December
          // calendar where the adjusted day belongs to the previous year.
          const prefix=title.match(/^\[\s*(\d{1,2})\s*\/\s*(\d{1,2})\s*\]\s*/)
          if(prefix){
            const month=+prefix[1],day=+prefix[2]
            const year=y+(m===12&&month===1?1:m===1&&month===12?-1:0)
            if(year<1900||year>9999||month<1||month>12||!dayNumber(day,daysIn(year,month))){
              issues.add(invalid)
              return
            }
            raw=date(year,month,day)
            title=title.slice(prefix[0].length)
          }else if(/^\[\s*\d+\s*\//.test(title)){
            issues.add(invalid)
            return
          }
        }
        if(!title)return
        rows.push({sheet,addr,raw,date:date(y,m,d),title,checked:mark==='☑',kind,mark})
      }
      if(annual){
        const years=[...header.matchAll(/(?:^|\D)(\d{4})년/g)]
        if(years.length!==1||+years[0][1]<1900){
          issues.add(invalid)
          continue
        }
        for(let m=1;m<=12;m++){
          const r=m+3
          if(compact(literal(s['A'+r])).replace(/^0/,'')!==m+'월'){
            if(compact(s['C'+r]?.v))issues.add(invalid)
            continue
          }
          add('B'+r,'C'+r,+years[0][1],m,1,'annual')
        }
        continue
      }
      const year=+periods[0][1],month=+periods[0][2]
      const labels=[...boxCols].map(c=>compact(literal(s[c+'3'])))
      const expanded=labels.every((v,i)=>v===weekdays[i]+'요일')
      if(periods.length!==1||year<1900||month<1||month>12||
        (!expanded&&!labels.every((v,i)=>v===weekdays[i]))){
        issues.add(invalid)
        continue
      }
      const first=new Date(Date.UTC(year,month-1,1)).getUTCDay()
      const count=daysIn(year,month),weeks=Math.ceil((first+count)/7)
      const step=expanded?11:7
      // Find a hard stop even when the payment header itself is a formula.
      let stop=Infinity
      for(let r=4;r<=240;r++)if(compact(s['A'+r]?.v)==='기준일'){stop=r;break}
      function grid(start,stride,secondary){
        for(let d=1;d<=count;d++){
          const pos=first+d-1,column=pos%7
          const r=start+stride*Math.floor(pos/7),c=boxCols[column]
          if(r>=stop)break
          const heading=s[c+r]
          if(literal(heading)!==d){
            if(heading?.v!=null||heading?.f||heading?.F)issues.add(invalid)
            continue
          }
          for(let k=1;k<stride&&r+k<stop;k++){
            // Daily routines occupy five rows, followed by a divider and
            // user-entered work. Both groups share the printed day above.
            if(secondary&&k===6)continue
            add(c+(r+k),titleCols[column]+(r+k),year,month,d)
          }
        }
      }
      grid(4,step,false)
      if(expanded){
        // Some templates retain a blank fifth week in a four-week February.
        const starts=[...new Set([weeks,5,6])].filter(w=>w>=weeks).map(w=>5+step*w)
          .filter(r=>r<stop&&literal(s[boxCols[first]+r])===1)
        if(starts.length===1)grid(starts[0],20,true)
        else if(starts.length>1)issues.add(invalid)
      }else if(Number.isFinite(stop)){
        // Compact overflow rows have two independent sets of printed day,
        // title and checkmark. Never infer a day from the title or holiday list.
        if(![4,5,6].some(w=>w>=weeks&&stop===4+step*w+9)||unsafe(s['A'+stop])){
          issues.add(invalid)
          continue
        }
        for(let r=stop-7;r<stop;r++)for(const [dayCol,label,box] of ['ABE','FHG']){
          const day=literal(s[dayCol+r])
          if(dayNumber(day,count))add(box+r,label+r,year,month,day)
          else if(compact(s[label+r]?.v))issues.add(invalid)
        }
      }
    }
    if(!rows.length)issues.add('연결할 수 있는 인수인계 업무 체크 칸을 찾지 못했습니다.')
    return {rows,issues:[...issues]}
  }
  self.ManualReader={read}
})()
