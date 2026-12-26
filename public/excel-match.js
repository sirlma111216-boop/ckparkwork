// Runs in the import worker. Only compare() results may leave the local
// reconciliation process. Never include cell values in a diff or an error.
self.ExcelMatch = (() => {
  'use strict'
  const dayMs = 86400000
  const dateHeader = /^(입금|거래|수납)?(날짜|일|일자|일시)$/
  const nameHeader = /^(입금자|입금인|송금인|보낸분|보내신분)(성?명)?(\(보호자\))?$/
  const amountHeader = /^(입금액|입금금액|금액|수납액|수납금액|총계)(\(원\))?$/
  const bankLayout = [dateHeader,nameHeader,/^환자명?$/,/^구분$/,/^외래정산$/,/^중간정산$/,
    /^중도금$/,/^퇴원정산$/,/^병원비(총계|합계)$/,/^간병비$/,/^(총계|합계)$/]
  const cashLayout = [dateHeader,/^양방현금$/,/^한방현금$/,/^진료비합계$/,/^간병비현금$/]
  const clean = value => String(value ?? '').trim()
  const alphabet = [...'ABCDEFGHIJKLMNOPQRSTUVWXYZ']
  const cols = [...alphabet,...alphabet.map(c=>'A'+c)]
  const startOfAmounts = width => width===11 ? 4 : width===5 ? 1 : 2

  // Accept true Excel dates (including workbooks using the 1904 date system)
  // and unambiguous calendar dates. Reject invalid dates rather than rolling
  // them over to the following month.
  function asDate(value, date1904) {
    const v = clean(value)
    if (/^\d{5}(\.\d+)?$/.test(v)) {
      const d = new Date(Date.UTC(1899,11,30)+(Math.floor(+v)+(date1904?1462:0))*dayMs)
      return d.getUTCFullYear()>=1990 && d.getUTCFullYear()<=2099 ? d.toISOString().slice(0,10) : ''
    }
    const match = /^(20\d\d)\s*[-.\/년]\s*(\d{1,2})\s*[-.\/월]\s*(\d{1,2})(?:일|\.|\s|T|$)/.exec(v)
      || /^(20\d\d)(\d\d)(\d\d)$/.exec(v)
    if (!match) return ''
    const d = new Date(Date.UTC(+match[1],+match[2]-1,+match[3]))
    return d.getUTCMonth()===+match[2]-1 && d.getUTCDate()===+match[3] ? d.toISOString().slice(0,10) : ''
  }

  function valueOf(cell, money) {
    const v = clean(cell?.v)
    if (!v || !money) return v
    if (!/^[+-]?(?:\d+|\d{1,3}(?:,\d{3})+)(?:\.\d+)?(?:[Ee][+-]?\d+)?(?:\s*원)?$/.test(v)) return v
    const n = Number(v.replace(/[,원]/g,''))
    return Number.isFinite(n) ? String(+n.toFixed(5)) : v
  }

  function layout(ws, kind, sheet, end) {
    const name = sheet.replace(/\s/g,'')
    const hana = /하나/.test(name), kb = /국민|KB/i.test(name)
    const channel = hana ? 'hana' : kb ? 'kb' : 'general'
    for (let r=1; r<=Math.min(end,30); r++) {
      const headers = cols.map(c=>clean(ws[c+r]?.v).replace(/\s/g,''))
      if (!headers.some(h=>dateHeader.test(h))) continue
      const matches = layout => cols.flatMap((_,i)=>
        layout.every((pattern,j)=>pattern.test(headers[i+j])) ? [cols.slice(i,i+layout.length)] : [])
      if (kind!=='bank') {
        const cash = matches(cashLayout)
        if (cash.length===1) return {channel:'cash',header:r,columns:cash[0]}
      }
      if (kind==='cash' || (hana && kb) || name.includes('현금')) continue
      const bank = matches(bankLayout)
      if (bank.length===1) return {channel,header:r,columns:bank[0]}
      // Never reinterpret a damaged or ambiguous settlement section as a
      // three-column bank export, even if its left-hand inputs still exist.
      if (bank.length>1 || headers.some(h=>/^(외래정산|중간정산|퇴원정산|병원비총계)$/.test(h))) continue
      const simple = [dateHeader,nameHeader,amountHeader].map(rx=>cols.filter((_,i)=>rx.test(headers[i])))
      if (simple.every(list=>list.length===1)) return {channel,header:r,columns:simple.flat()}
    }
    return null
  }

  function extract(wb, kind) {
    if (!['bank','cash','receipt'].includes(kind)) return {}
    const date1904 = !!wb.Workbook?.WBProps?.date1904
    const channels = {}, ambiguous = new Set()
    for (const sheet of wb.SheetNames) {
      const ws = wb.Sheets[sheet]
      const end = Number(ws?.['!ref']?.match(/(\d+)$/)?.[1])
      if (!end || end>1048576) continue
      const spec = layout(ws,kind,sheet,end)
      if (!spec) continue
      const {channel,header,columns} = spec
      const moneyStart = startOfAmounts(columns.length)
      const rows = []
      for (let row=header+1; row<=end; row++) {
        const first = ws[columns[0]+row]
        if (!first || first.t==='e') continue
        const date = asDate(first.v,date1904)
        if (!date) continue
        let invalid = false
        const values = columns.map((c,j)=>{
          if (!j) return date
          const cell = ws[c+row]
          if (cell?.t==='e' || (cell?.f && cell.v==null)) invalid = true
          return valueOf(cell,j>=moneyStart)
        })
        if (columns.length===3 && (!values[1] || !values[2] ||
            (values[2]!=='-' && !Number.isFinite(Number(values[2]))))) invalid = true
        rows.push({date,row,values,cols:columns,sheet,invalid})
      }
      if (rows.length) {
        if (channels[channel]) ambiguous.add(channel)
        else channels[channel] = rows
      }
    }
    // Do not mix two accounts, historical copies or subtotals in one run.
    for (const channel of ambiguous) delete channels[channel]
    return channels
  }

  function bounds(rows) {
    let first='',last=''
    for (const {date} of rows) {
      if (!first || date<first) first = date
      if (date>last) last = date
    }
    return [first,last]
  }
  function compare(a=[],b=[],range={}) {
    const [fromA,toA] = bounds(a), [fromB,toB] = bounds(b)
    const diff = []
    const stats = {na:a.length,nb:b.length,fromA,toA,fromB,toB,lo:'',hi:'',m:0,n:0,
      same:0,fmt:0,fuzzy:0,left:0,right:0,diff}
    const fail = reason => ({...stats,reason})
    if (!a.length || !b.length) return fail('양쪽에 읽을 수 있는 입금 자료가 필요합니다.')
    const width = a[0].values.length
    if (width!==b[0].values.length) return fail('두 장부의 열 구성이 다릅니다. 같은 형식을 선택해 주세요.')
    const lo = range.lo || (fromA>fromB ? fromA : fromB)
    const hi = range.hi || (toA<toB ? toA : toB)
    if (hi<lo) return fail('두 장부의 입금 기간이 겹치지 않습니다.')
    const within = r=>r.date>=lo && r.date<=hi
    const left = new Set(a.filter(within)), right = new Set(b.filter(within))
    if (!left.size && !right.size) return fail('선택한 기간에 입금 내역이 없습니다.')
    Object.assign(stats,{lo,hi,m:left.size,n:right.size})
    const moneyStart = startOfAmounts(width)
    function index(rows,field) {
      const map = new Map()
      for (const r of rows) {
        if (r.invalid) continue
        const values = field(r.values)
        if (!values) continue
        const key = JSON.stringify(values)
        if (!map.has(key)) map.set(key,[])
        map.get(key).push(r)
      }
      return map
    }
    // Multiset matching: consume each occurrence once. Weaker keys may
    // nominate a pair for review only when both remaining sides are unique.
    function pair(field,method) {
      const byKey = index(right,field)
      for (const [key,ls] of index(left,field)) {
        const rs = byKey.get(key)
        if (!rs || (method==='fuzzy' && (ls.length!==1 || rs.length!==1))) continue
        const count = Math.min(ls.length,rs.length)
        stats[method]+=count
        for (let i=0; i<count; i++) {
          const x=ls[i], y=rs[i]
          left.delete(x)
          right.delete(y)
          if (method==='same') continue
          const changed = y.cols.filter((_,j)=>x.values[j]!==y.values[j])
          const blankOnly = y.values.every((v,j)=>x.values[j]===v ||
            (j>=moneyStart && ['','0'].includes(v) && ['','0'].includes(x.values[j])))
          diff.push([x.date,x.row,y.row,changed.join(','),method==='fmt' ? 3 : blankOnly ? 1 : 0])
        }
      }
    }
    pair(v=>v,'same')
    pair(v=>v.map((s,i)=>i>=moneyStart && s==='-' ? '0' : s),'fmt')
    pair(v=>{
      const key = width===11 ? [v[0],v[1],v[2],v[10]] : width===5 ? [v[0]] : [v[0],v[1]]
      return key.every(Boolean) ? key : null
    },'fuzzy')
    stats.left=left.size
    stats.right=right.size
    for (const rows of [left,right]) {
      for (const r of rows) {
        const blank = !r.invalid && r.values.slice(1).every(s=>s===''||s==='0')
        diff.push([r.date,rows===left?r.row:0,rows===right?r.row:0,'',blank?2:0])
      }
    }
    diff.sort((x,y)=>y[0].localeCompare(x[0]) || y[1]-x[1] || y[2]-x[2])
    return stats
  }
  return {extract,compare}
})()
