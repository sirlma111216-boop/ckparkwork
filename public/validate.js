// Shared by Pages Functions and the browser backup importer.
export function validState(data) {
  const obj = v => !!v && typeof v === 'object' && !Array.isArray(v)
  const string = v => typeof v === 'string'
  const strings = v => Array.isArray(v) && v.every(string)
  const number = (v, min, max) => Number.isInteger(v) && v >= min && v <= max
  const date = d => string(d) && /^\d{4}-\d{2}-\d{2}$/.test(d) &&
    !isNaN(Date.parse(d)) && new Date(d).toISOString().startsWith(d)
  const key = x => /^[a-z0-9:-]{1,120}$/i.test(x) && !Object.hasOwn(Object.prototype,x)
  const map = (v,check) => obj(v) && Object.entries(v).every(([k,x]) => key(k) && check(x))
  const task = t => obj(t) && (t.deleted === true || (
    string(t.title) && t.title.trim().length > 0 &&
    number(t.g,0,3) && (t.note === undefined || string(t.note)) &&
    (t.n === undefined || number(t.n,1,31)) &&
    (t.yearMonth === undefined || number(t.yearMonth,1,12)) &&
    (t.raw === undefined || date(t.raw)) &&
    (t.payment === undefined || number(t.payment,1,31)) &&
    (t.type === undefined || string(t.type))))
  // Reject accidental workbook contents, filenames, paths and unrestricted text in the shared index.
  const shape=(v,list)=>obj(v)&&Object.keys(v).every(k=>list.includes(k))
  const uuid=v=>string(v)&&/^[a-f0-9]{8}-(?:[a-f0-9]{4}-){3}[a-f0-9]{12}$/.test(v)
  const period=v=>string(v)&&/^(19\d\d|[2-9]\d{3})-(0[1-9]|1[012])$/.test(v)&&v.slice(0,4)!=='9999'
  const kind=v=>string(v)&&/^(bank|receipt|cash|careWork|carePay|staff|attendance|payroll|transfer|tax|insurance|pension|ledger|report|card|feeTotal|feeDetail|expense|monthly|sales|manual|other)$/.test(v)
  const plans=/^\d{4}-\d\d:[0-3]:(deposits|wages|care|withholding|insurance|pension|fees|card|expense|daily|closing|sales|staff|manual|other)$/
  const index=(m,check)=>m===undefined||obj(m)&&Object.entries(m).every(([k,v])=>check(k,v))
  return obj(data) && date(data.start) &&
    index(data.excel,(id,v)=>uuid(id)&&shape(v,['ym','g','k','at','s'])&&period(v.ym)&&
      number(v.g,0,3)&&kind(v.k)&&number(v.at,1,9e15)&&['ok','review'].includes(v.s))&&
    index(data.xplan,(id,v)=>plans.test(id)&&period(id.slice(0,7))&&shape(v,['day','due','needs','hidden'])&&
      date(v.day)&&period(v.day.slice(0,7))&&(v.due===''||date(v.due)&&period(v.due.slice(0,7)))&&
      (v.hidden===undefined||typeof v.hidden==='boolean')&&Array.isArray(v.needs)&&v.needs.length>0&&
      v.needs.length<=22&&v.needs.every(kind)&&v.needs.length===new Set(v.needs).size)&&
    index(data.xmatch,(id,v)=>/^\d{4}-\d\d:[0-3]$/.test(id)&&period(id.slice(0,7))&&
      shape(v,['id','src','s'])&&uuid(v.id)&&['ok','fail','review'].includes(v.s)&&
      Array.isArray(v.src)&&v.src.length===3&&v.src.every(k=>k===''||uuid(k)))&&
    (data.workflow===undefined || (data.workflow===2 &&
      map(data.completedOn,list=>Array.isArray(list)&&list.length<=4&&list.every(x=>x===null||date(x))))) &&
    Array.isArray(data.tasks) && data.tasks.every(t => task(t) && string(t.id) && key(t.id) && (t.n || t.daily || date(t.raw))) &&
    new Set(data.tasks.map(t => t.id)).size === data.tasks.length &&
    map(data.edits,task) && map(data.rules,task) && map(data.progress,p => number(p,0,6)) &&
    strings(data.off) && data.off.every(date) && strings(data.work) && data.work.every(date) &&
    strings(data.groups) && data.groups.length === 4 && map(data.annual,strings) &&
    strings(data.templates) && data.templates.length === 12 &&
    strings(data.guides) && Array.isArray(data.payments) &&
    data.payments.every(p => obj(p) && number(p.n,1,31) && string(p.title))
}
