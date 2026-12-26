// Local-only previews of existing withholding and retirement forms.
// Preserve the workbook's own choices of tax treatment and contribution amounts.
;(()=>{
  'use strict'
  const compact=v=>String(v??'').replace(/\s+/g,'')
  const clean=v=>compact(v).replace(/^[◈•·■▶※]+|[◈•·■▶※]+$/g,'')
  const empty=v=>v==null||compact(v)===''
  const fmt=v=>Number.isFinite(v)?v.toLocaleString('ko-KR'):'확인 필요'
  const sum=(rows,key)=>rows.reduce((a,r)=>a+(r[key]||0),0)
  const val=v=>typeof v==='number'&&Number.isFinite(v)?v:null
  const pad=m=>String(m).padStart(2,'0')
  const ymOf=(y,m)=>m>=1&&m<=12?Number(y)+'-'+pad(Number(m)):''
  const ymFrom=v=>{
    const m=compact(v).match(/(\d{4})[년.\-/](\d{1,2})(?!\d)/)
    return m?ymOf(m[1],m[2]):''
  }
  function previous(ym){
    const [y,m]=ym.split('-').map(Number)
    return ymOf(m===1?y-1:y,m===1?12:m-1)
  }
  function coverMonth(get){
    const m=compact(get('A5')).match(/(?:(\d{4})년)?(\d{1,2})월귀속/)
    if(!m)return ''
    if(m[1])return ymOf(m[1],m[2])
    const report=ymFrom(get('A2'))
    if(!report)return ''
    const [y,month]=report.split('-').map(Number)
    return ymOf(y-(Number(m[2])>month?1:0),m[2])
  }
  const types={payroll:'급여대장',tax:'원천세',carePay:'간병비',staff:'인사 명단',transfer:'이체 내역',insurance:'보험 내역',pension:'퇴직연금'}
  function references(ctx,model){
    const rows=[],matches=[]
    for(const [kind,books] of Object.entries(ctx.sources||{})){
      for(const [i,wb] of books.entries()){
        const name=(types[kind]||'기타')+' '+(i+1)
        if(kind==='payroll'){
          const book=self.readWageBook?.(wb)
          const valid=book?.rows?.length&&book.ym===ctx.ym
          rows.push([name,book?.ym||'미확인',valid?book.rows.length+'명 · 귀속월 일치':'대조 제외'])
          if(valid&&!book.incomplete)matches.push(book)
          else model.issues.push(name+'의 귀속월 또는 인원 내역을 확인하세요. 선택한 월의 급여대장만 대조합니다.')
        }else if(kind==='tax'||kind==='pension'){
          const months=wb.SheetNames.map(s=>kind==='tax'?coverMonth(a=>wb.Sheets[s][a]?.v):pensionLayout(wb,s)?.ym).filter(Boolean)
          const ok=months.includes(ctx.ym)
          rows.push([name,ok?ctx.ym:months[0]||'미확인',ok?'해당 월 자료 있음':months.length?'다른 월 자료':'대상 기간 직접 확인'])
        }else rows.push([name,'직접 검토',wb.SheetNames.length+'개 시트 · 첨부 확인만'])
      }
    }
    if(matches.length>1)model.issues.push('해당 월 급여대장이 여러 개입니다. 중복 대조를 피하려면 한 개만 선택하세요.')
    if(rows.length)model.sections.push({title:'참고 자료 확인',columns:['분류','귀속월','확인 결과'],rows})
    return matches.length===1?matches[0]:null
  }

  // Accept only the arithmetic actually present on the cover sheets. Unsupported
  // formulas and cyclic references do not fall back to stale workbook caches.
  function evaluator(ws,get){
    const seen=new Set(),cache=new Map()
    function calc(addr,depth=0){
      if(cache.has(addr))return cache.get(addr)
      if(seen.has(addr)||depth>32||ws[addr]?.t==='e')return null
      const f=compact(ws[addr]?.f).replace(/\$/g,'').toUpperCase()
      if(!f)return empty(get(addr))?0:val(get(addr))
      if(f.length>1024)return null
      seen.add(addr)
      let total=0
      const range=f.match(/^SUM\(([C-F])(\d{1,4}):\1(\d{1,4})\)$/)
      const round=f.match(/^ROUNDDOWN\((.+),-1\)$/)
      const terms=(round?round[1]:f).replace(/^\(([^()]+)\)$/,'$1')
      if(range&&+range[3]>=+range[2]&&+range[3]-range[2]<=250){
        for(let i=+range[2];i<=+range[3];i++){
          const key=range[1]+i
          if(typeof get(key)==='string'&&!ws[key]?.f&&ws[key]?.t!=='e')continue // Excel SUM ignores text.
          const n=calc(key,depth+1)
          if(n==null){total=null;break}
          total+=n
        }
      }else if(/^[+-]?[C-F]\d{1,4}(?:[+-][C-F]\d{1,4})*$/.test(terms)){
        for(const m of terms.matchAll(/([+-]?)([C-F]\d+)/g)){
          const n=calc(m[2],depth+1)
          if(n==null){total=null;break}
          total+=m[1]==='-'?-n:n
        }
        if(round&&total!=null)total=Math.trunc(total/10)*10
      }else total=null
      seen.delete(addr)
      cache.set(addr,total)
      return total
    }
    return calc
  }

  function coverLayout(ws){
    return /인원/.test(compact(ws.C8?.v))&&/급여/.test(compact(ws.D8?.v))&&/소득세/.test(compact(ws.E8?.v))&&/주민세|지방소득세/.test(compact(ws.F8?.v))
  }
  function coverBlocks(ws){
    const blocks=[]
    let footer,employee,period=''
    for(let i=6;i<=200;i++){
      const a=clean(ws['A'+i]?.v),b=clean(ws['B'+i]?.v),c=clean(ws['C'+i]?.v)
      if(/귀속/.test(a))period=a.split('원천')[0]
      if(/납부할총세액/.test(b)||(/소득세/.test(compact(ws['E'+i]?.v))&&/주민세|지방소득세/.test(compact(ws['F'+i]?.v))&&!c&&ws['E'+(i+1)]?.f))footer=i
      if(/종업원분/.test(b))employee=i
      if(!/^(인원수?|성명)$/.test(c)||!/소득세/.test(compact(ws['E'+i]?.v))||!/주민세|지방소득세/.test(compact(ws['F'+i]?.v)))continue
      for(let j=i+1;j<=i+60;j++){
        if(/^(총계|합계)$/.test(compact(ws['B'+j]?.v))||/^SUM\(/i.test(ws['E'+j]?.f||'')){
          const title=clean(ws['B'+(i-1)]?.v)||'소득 내역'
          blocks.push({start:i+1,end:j,head:c,title:period?period+' · '+title:title})
          break
        }
        if(/^(인원수?|성명)$/.test(compact(ws['C'+j]?.v)))break
      }
    }
    return {blocks,footer,employee}
  }
  function comparePay(book,get,model,allowed){
    const rows=book?.rows
    const proposals={}
    if(!rows){
      model.notes.push('같은 사업장의 해당 월 급여대장 한 개를 참고 자료로 선택하면 근로소득 첫 줄을 대조합니다.')
      return proposals
    }
    const lines=[]
    for(const [label,col,key] of [['인원','C',''],['지급합계','D','gross'],['소득세','E','tax'],['지방소득세','F','local']]){
      const count=key?rows.filter(r=>Number.isFinite(r[key])).length:rows.length
      const n=!count?null:key?sum(rows,key):count,old=val(get(col+'9'))
      const diff=old!=null&&n!=null?old-n:null
      const status=diff===0?'일치':diff==null?'직접 확인':'차이 '+fmt(diff)
      lines.push([label,fmt(n),fmt(old),status+(count<rows.length?' · 빈칸 '+(rows.length-count)+'건':'')])
      if(key&&book.total?.[key]!=null&&n!==book.total[key]){
        model.issues.push('급여대장 '+label+' 합계 행과 개인별 합산액이 달라 자동 입력에서 제외했습니다.')
        continue
      }
      if(key==='gross'||n==null||!allowed)continue
      if(count<rows.length&&book.total?.[key]==null){
        model.issues.push('급여대장 '+label+' 중 빈칸이 있고 합계 행이 없어 자동 입력에서 제외했습니다.')
        continue
      }
      if(n!==old){
        proposals[col]=n
        model.issues.push('근로소득 '+label+' 칸을 확인하세요. 급여대장과 '+(diff==null?'대조할 수 없습니다.':fmt(Math.abs(diff))+(key?'원':'명')+' 차이가 납니다.'))
      }
    }
    model.sections.push({title:'급여대장과 근로소득 대조',description:'차이는 표지에서 급여대장을 뺀 값입니다. 공제액은 숫자가 있는 행만 합산하며, 지급합계는 비과세 등 차이가 있을 수 있어 자동으로 채우지 않습니다.',columns:['항목','급여대장','표지 첫 줄','검토'],rows:lines})
    return proposals
  }

  self.FormDrivers.tax=ctx=>{
    const {wb,ym}=ctx
    const covers=wb.SheetNames.filter(s=>coverLayout(wb.Sheets[s]))
    const sheet=ctx.sheet||covers.find(s=>coverMonth(a=>wb.Sheets[s][a]?.v)===ym)||covers[0]||wb.SheetNames[0]
    const model={sheet,notes:[],issues:[],sections:[],stats:[]}
    const {notes,issues,sections}=model
    const ws=wb.Sheets[sheet],get=addr=>ctx.value(sheet,addr),calc=evaluator(ws,get)
    const input=(addr,type='text',suggest)=>ctx.cell(sheet,addr,type,suggest,suggest!=null?'해당 월 급여대장 · 근로소득 첫 줄':'')
    const payroll=references(ctx,model)
    if(!covers.includes(sheet)){
      issues.push('근로소득 인원수·총급여액·소득세·주민세가 있는 원천세 표지 시트를 선택하세요.')
      return model
    }
    const {blocks,footer,employee}=coverBlocks(ws)
    const period=coverMonth(get)
    if(period!==ym)issues.push('이 표지의 귀속월은 '+(period||'미확인')+'입니다. '+ym+' 자료를 사용하려면 귀속월과 신고일을 먼저 확인하세요.')
    notes.push('귀속월은 신고일과 구분해 읽습니다. 세율을 적용하지 않고 표지에 입력된 금액과 기존 합계 수식으로 계산합니다.')
    const titleRows=[['신고일과 제목',input('A2')],['귀속월',input('A5')]]
    if(footer)titleRows.push(['납부일 표시',input('B'+footer)])
    sections.unshift({title:'표지와 신고 기간',columns:['구분','표지 문구'],rows:titleRows})
    const props=comparePay(payroll,get,model,period===ym)
    const summary=[],details=[],unknown=[],omitted=new Set()
    const taxTotals=['E','F'].map(col=>{
      const key=col+(footer+1)
      if(!footer||!ws[key]?.f){unknown.push('총납부세액 '+col+'열');return null}
      const n=calc(key)
      if(n==null)unknown.push(key)
      return n
    })
    model.stats=[['근로소득 인원',get('C9')??'—','명'],['소득세',fmt(taxTotals[0]),'원'],['주민세',fmt(taxTotals[1]),'원'],['두 세목 합계',taxTotals.includes(null)?'확인 필요':fmt(taxTotals[0]+taxTotals[1]),'원']]
    for(const {start,end,head,title} of blocks){
      const rows=[]
      for(let i=start;i<end;i++){
        const fields=['C','D','E','F','G'].map(col=>{
          const addr=col+i
          const text=col==='G'||(col==='C'&&head==='성명')||(!empty(ws[addr]?.v)&&typeof ws[addr].v==='string')
          if(!text&&!empty(get(addr))&&val(get(addr))===null)unknown.push(addr)
          return input(addr,text?'text':'number',i===9&&!text?props[col]:undefined)
        })
        rows.push([i,...fields])
      }
      const amounts=['D','E','F'].map(col=>{
        const key=col+end
        if(!ws[key]?.f){unknown.push(key);return '확인 필요'}
        const n=calc(key)
        if(n==null)unknown.push(key)
        if(col!=='D'&&footer&&ws[col+(footer+1)]?.f){
          const refs=compact(ws[col+(footer+1)].f).replace(/\$/g,'').toUpperCase().match(/[A-Z]+\d+/g)||[]
          if(!refs.includes(key))omitted.add(title+' ('+end+'행)')
        }
        return fmt(n)
      })
      summary.push([title,...amounts])
      details.push({title,description:'원본 '+start+'~'+(end-1)+'행 · 금액은 원 단위입니다.',columns:['행',head,compact(ws['D'+(start-1)]?.v)||'지급액','소득세','주민세','비고'],rows})
    }
    if(!blocks.some(b=>b.start===9))issues.push('근로소득 입력 구역을 읽지 못했습니다. 표지의 소계 위치를 확인하세요.')
    if(unknown.length)issues.push('계산할 수 없는 칸이 있습니다. Excel에서 확인하세요. '+unknown.slice(0,8).join(', '))
    if(omitted.size)issues.push('총납부세액 수식이 다음 소계 칸을 직접 참조하지 않습니다. 원본 수식과 포함 범위를 확인하세요. '+[...omitted].join(', '))
    if(summary.length)sections.push({title:'소득 구분별 소계',description:'기존 수식으로 다시 계산한 값입니다. 총납부세액에는 원본의 가감과 절사 방식이 적용됩니다.',columns:['구분','급여·지급액','소득세','주민세'],rows:summary})
    sections.push(...details)
    if(employee)sections.push({title:'주민세 종업원분',description:'표지의 소득세·주민세 합계와 구분해 표시합니다.',columns:['항목','금액'],rows:[['종업원분',input('E'+(employee+1),'number')]]})
    return model
  }

  // Bank account and resident number columns are deliberately omitted.
  function pensionLayout(wb,sheet){
    const ws=wb.Sheets[sheet]
    if(!ws||/validation|example|예시|샘플|작성방법/i.test(sheet))return null
    const get=a=>compact(ws[a]?.v)
    if(/성명|가입자명/.test(get('A4'))&&/전월/.test(get('B4'))&&/부담금/.test(get('C4'))){
      return {sheet,ws,mode:'check',ym:ymFrom(get('A2'))||ymFrom(sheet),start:5}
    }
    for(let i=1;i<=18;i++){
      if(!/^(성명|가입자명)$/.test(get('A'+i))||!/주민.*번호/.test(get('B'+i)))continue
      const hdr=/입금신청금액/.test(get('C'+i))?i+1:i
      if(!/(기업|사용자)부담금/.test(get('C'+hdr)))continue
      return {sheet,ws,mode:'bank',ym:ymFrom(sheet),start:hdr+1,personal:/(개인|가입자)부담금/.test(get('D'+hdr))}
    }
    return null
  }
  function roster(layout,get){
    const rows=[],index=new Map()
    const {start,ws,mode,personal}=layout
    let total
    for(let i=start;i<start+1000;i++){
      const name=compact(get('A'+i))
      if(/^(총계|합계|계)$/.test(name)){total=i;break}
      if(!name&&empty(get('C'+i))&&!(personal&&!empty(get('D'+i)))&&!(mode==='check'&&ws['D'+i]?.f))continue
      const amount=col=>val(get(col+i))
      const item={name,i,c:amount('C'),b:mode==='check'?amount('B'):null,d:personal?amount('D'):null}
      rows.push(item)
      if(name)index.set(name,index.has(name)?null:item)
    }
    return {rows,index,total}
  }
  function crossCheck(layouts,mode,ym,issues){
    const options=layouts.filter(l=>l?.mode===mode&&(l.ym===ym||(!l.ym&&mode==='bank')))
    const label=mode==='bank'?'입금명부':'명단확인용'
    if(options.length>1)issues.push(label+' 시트가 여러 개입니다. 해당 월 자료 한 건만 선택해 주세요.')
    if(!options.length&&layouts.some(l=>l?.mode===mode))issues.push(label+' 자료의 월이 '+ym+'과 달라 대조에서 제외했습니다.')
    if(options.length!==1)return null
    const l=options[0]
    return roster(l,a=>l.ws[a]?.v)
  }
  const mask=name=>/^[가-힣a-zA-Z]{2,}$/.test(name)?name.slice(0,1)+'＊＊':'—'
  self.FormDrivers.pension=ctx=>{
    const {wb,ym}=ctx
    const layouts=wb.SheetNames.map(s=>pensionLayout(wb,s)).filter(Boolean)
    const sheet=ctx.sheet||layouts.find(l=>l.ym===ym)?.sheet||layouts[0]?.sheet||wb.SheetNames[0]
    const model={sheet,notes:[],issues:[],sections:[],stats:[]}
    const {issues,notes,sections}=model
    const l=layouts.find(x=>x.sheet===sheet)
    if(!l){
      issues.push('퇴직연금 명단확인용 또는 실제 입금명부 시트를 선택하세요. 예시·작성방법 시트는 작성하지 않습니다.')
      return model
    }
    const check=l.mode==='check',get=a=>ctx.value(sheet,a),input=(...args)=>ctx.cell(sheet,...args)
    const targetMonth=check?ymFrom(get('A2'))||ymFrom(sheet):l.ym
    const active=targetMonth===ym||(!check&&!targetMonth)
    if(!active)issues.push('원본 귀속월과 선택한 '+ym+'이 달라 다른 자료의 금액 제안을 중단했습니다.')
    const payroll=references(ctx,model)
    const names=payroll?new Set(payroll.rows.map(r=>compact(r.name))):null
    const extra=(ctx.sources?.pension||[]).flatMap(w=>w.SheetNames.map(s=>pensionLayout(w,s))).filter(Boolean)
    const refs=[...layouts.filter(x=>x.sheet!==sheet),...extra]
    const src=active?crossCheck(refs,check?'bank':'check',ym,issues):null
    const prior=check&&active?layouts.filter(x=>x.mode==='check'&&x.sheet!==sheet&&x.ym===previous(ym)):[]
    const prev=prior.length===1?roster(prior[0],a=>ctx.value(prior[0].sheet,a)):null
    if(prior.length>1)issues.push('전월 시트가 여러 개여서 이월 금액을 제안하지 않습니다.')
    if(!check&&!targetMonth||check&&src)notes.push('입금명부에 귀속월이 없을 수 있습니다. 금액 반영 전 사업장·귀속월·동명이인을 확인하세요.')
    notes.push('성명이 양쪽에서 각각 한 번만 나온 경우에 대조합니다. 퇴직연금에 급여대장의 국민연금 공제액을 쓰지 않습니다.')
    if(check){
      if(!prev)notes.push('같은 문서에 전월 명단이 있으면 전월 부담금을 비교합니다.')
      const header=compact(get('C4')).match(/(\d{1,2})월/)
      if(header&&+header[1]!==+ym.slice(5))issues.push('부담금 열 제목의 월과 귀속월이 다릅니다.')
      sections.unshift({title:'기준월',columns:['표시 위치','문구'],rows:[['명단 기준월',input('A2')],['당월 열 제목',input('C4')]]})
    }else{
      notes.push('은행 양식의 가입자 이름·주민번호·계좌번호는 수정하지 않습니다. 가입자 확인은 원본 행 번호를 기준으로 하세요.')
      if(!src)notes.push('같은 달의 명단확인용 문서를 참고 자료로 선택하면 기업부담금을 대조합니다.')
    }
    const {rows,index,total}=roster(l,get)
    if(!rows.length)issues.push('입력된 가입자 행이 없습니다. 원본의 성명과 부담금 열을 확인하세요.')
    const details=[],comparisons=[],first=[],missing=[],unmatched=[],oldMismatch=[],duplicates=[],invalid=[],formula=[]
    for(const row of rows){
      const {name,i,b,c,d}=row
      const id=String(i)+'행 · '+mask(name)
      const unique=name&&index.get(name)!=null
      const other=unique&&src?.index.get(name),last=unique&&prev?.index.get(name)
      const ambiguous=name&&(!unique||src?.index.get(name)===null||prev?.index.get(name)===null)
      if(ambiguous)duplicates.push(i)
      if(!name||c==null||c<0||check&&b==null||l.personal&&!empty(get('D'+i))&&(d==null||d<0))invalid.push(i)
      if(names&&name&&!names.has(name))missing.push(i)
      const proposal=other&&other.c!=null&&other.c>=0&&!ambiguous?other.c:undefined
      const previousAmount=last&&last.c!=null&&last.c>=0&&!ambiguous?last.c:undefined
      if(check){
        const delta=c!=null&&b!=null?c-b:null
        if(previousAmount!=null&&b!==previousAmount)oldMismatch.push(i)
        if(!last&&prev)first.push(i)
        if(compact(l.ws['D'+i]?.f).replace(/\$/g,'').toUpperCase()!=='C'+i+'-B'+i)formula.push('D'+i)
        details.push([id,input('A'+i),input('B'+i,'number',previousAmount,'전월 명단 '+(last?.i||'')+'행의 당월 부담금'),input('C'+i,'number'),fmt(delta),input('E'+i)])
      }else{
        const line=[id,input('C'+i,'number',proposal,'명단확인용 '+(other?.i||'')+'행 기준 · 사업장과 가입자 재확인')]
        if(l.personal)line.push(input('D'+i,'number'),c==null?'확인 필요':fmt(c+(d||0)))
        details.push(line)
      }
      if(src){
        const result=ambiguous?'중복 성명':!other?'상대 명단에 없음':other.c==null||c==null?'금액 없음':other.c===c?'일치':'차이 '+fmt(c-other.c)
        if(result!=='일치')unmatched.push(i)
        comparisons.push([id,fmt(c),other?other.i+'행':'—',other?fmt(other.c):'—',result])
      }
    }
    const warning=(arr,label)=>{if(arr.length)issues.push(label+' '+arr.length+'건 · '+arr.slice(0,10).join(', ')+'행'+(arr.length>10?' 외':''))}
    warning(invalid,'이름·금액 확인')
    warning(duplicates,'중복 성명으로 자동 대조 제외')
    warning(oldMismatch,'전월 명단 금액과 차이')
    warning(unmatched,'상대 명단과 다른 내역')
    warning(missing,'급여대장에서 찾지 못한 성명')
    if(first.length)notes.push('전월 명단에서 확인되지 않은 '+first.length+'건은 신규 가입·성명 변경 여부를 확인하세요.')
    if(src){
      const only=src.rows.filter(r=>r.name&&!index.has(r.name))
      if(only.length)issues.push('상대 명단에만 '+only.length+'명이 있습니다. 가입자 추가·제외 여부를 확인하세요.')
      for(const r of only)comparisons.push(['—','—',r.i+'행 · '+mask(r.name),fmt(r.c),'상대 명단에만 있음'])
    }
    if(total){
      for(const col of check?['B','C','D']:['C']){
        const exp='SUM('+col+l.start+':'+col+(total-1)+')'
        if(compact(l.ws[col+total]?.f).replace(/\$/g,'').toUpperCase()!==exp)formula.push(col+total)
      }
    }else if(check)issues.push('총계 행을 찾지 못했습니다. 원본의 합산 범위를 확인하세요.')
    if(formula.length)issues.push('원본 수식이 표준 계산과 다른 칸은 Excel에서 확인하세요. '+formula.slice(0,10).join(', '))
    const count=rows.filter(r=>r.name).length,current=sum(rows,'c'),priorTotal=sum(rows,'b'),personal=sum(rows,'d')
    model.stats=[['명단 인원',count,'명'],...(check?[['전월 부담금',priorTotal,'원'],['당월 부담금',current,'원'],['증감',current-priorTotal,'원']]:[['기업부담금',current,'원'],...(l.personal?[['개인부담금',personal,'원'],['입금 합계',current+personal,'원']]:[])])]
    const columns=check?['원본','성명','전월 부담금','당월 부담금','증감','비고']:['원본','기업부담금',...(l.personal?['개인부담금','입금액']:[])]
    sections.unshift({title:check?'가입자별 부담금':'입금명부 작성',description:'합계는 입력된 숫자만 합산합니다. 빈칸·이상 금액은 제출 전 확인하세요.',columns,rows:details})
    if(comparisons.length)sections.push({title:'명단 간 기업부담금 대조',description:'차이는 현재 금액에서 상대 금액을 뺀 값입니다.',columns:['원본','현재 금액','상대 명단','상대 금액','결과'],rows:comparisons})
    return model
  }
})()
