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
  return obj(data) && date(data.start) &&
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
