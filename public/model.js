let groups=['공통','업무 A','업무 B','업무 C'],annual=Array(12).fill('');const week='일월화수목금토'
const date=d=>new Date(d+'T00:00:00Z'),iso=t=>new Date(t).toISOString().slice(0,10),add=(d,n)=>iso(+date(d)+86400000*n),dow=d=>date(d).getUTCDay(),month=(d,n=0)=>iso(Date.UTC(+d.slice(0,4),+d.slice(5,7)-1+n,1)),md=d=>+d.slice(5,7)+'/'+ +d.slice(8)
let db={edits:{},tasks:[],progress:{},off:[],rules:{},annual:{},work:[]}
function off(d){return [0,6].includes(dow(d))||(!db.work.includes(d)&&holidays[d])||db.off.includes(d)}
function holidayName(d){return db.off.includes(d)?'휴무':db.work.includes(d)?'':holidays[d]||''}
function before(d,n=0){while(off(d)||n>0){if(!off(d))n--;d=add(d,-1)}return d}
const approvalSteps=['엑셀·지출결의서 작성 및 잔액·자료 확인','과장 결재','이사장 결재','처리 및 증빙 서류철']
const approvalOffsets=[5,3,2,0]
function stepDates(d,approval){
 return (approval?approvalOffsets:[0]).map(n=>n?before(d,n):d)
}
function stepProgress(key,p,completed=today){
 const dates=db.completedOn[key]||[]
 const old=db.progress[key]||0
 // Keep old progress without inventing dates for work done before this update.
 db.completedOn[key]=Array.from({length:p},(_,i)=>i<old?(dates[i]||null):completed)
 db.progress[key]=p
}
function nextBusinessDay(d){while(off(d))d=add(d,1);return d}
function schedule(center){
 const out=[];for(let i=-1;i<=1;i++)estimate(+center.slice(0,4)+i)
 function put(base){
 const t={...base,...db.edits[base.key]}
 if(t.deleted)return
 if(base.type==='엑셀'&&base.sheetKeys) Object.assign(t,{g:base.g,raw:base.raw,a:true,sheetKeys:base.sheetKeys})
 else {delete t.checkKey;delete t.sheetKeys}
 t.d=base.type==='추가'?t.raw:before(t.raw)
 t.steps=t.a?approvalSteps:['완료']
 t.days=stepDates(t.d,t.a)
 t.p=Math.min(db.progress[t.key]||0,t.steps.length)
 t.done=t.p===t.steps.length
 t.next=t.days[t.p]||t.d
 out.push(t)
 }
 const repeating=rules(),routines=repeating.filter(t=>t.daily)
 for(let j=-2;j<=2;j++){
 const m=month(center,j),end=add(month(m,1),-1)
 for(const f of repeating.filter(x=>x.n&&(!x.yearMonth||x.yearMonth===+m.slice(5,7))&&(!x.raw||x.raw<=end))){
 const raw=add(m,Math.min(f.n,+end.slice(8))-1)
 put({...f,raw,key:m+':'+f.id,type:f.yearMonth?'매년':'매월'})
 }
 for(let d=m;d<=end;d=add(d,1))if(!off(d))routines.filter(x=>!x.raw||x.raw<=d).forEach(f=>put({...f,raw:d,key:d+':'+f.id,type:'매일'}))
 }
 db.tasks.filter(x=>!x.n&&!x.daily).forEach(t=>put({...t,key:t.id,type:'추가'}))
 if(typeof SheetPlan!=='undefined')SheetPlan.attach(out,put,center)
 for(const [key,t] of Object.entries(db.edits))if(!key.startsWith('xa:')&&t.raw&&!t.deleted&&!out.some(x=>x.key===key)&&!db.tasks.some(x=>x.id===key))put({...t,key,type:'수정'})
 return out.sort((a,b)=>a.next.localeCompare(b.next))
}
