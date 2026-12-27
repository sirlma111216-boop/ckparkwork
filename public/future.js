function rules(){return db.tasks.filter(t=>t.n||t.daily).map(t=>({...t,...db.rules[t.id]})).filter(t=>!t.deleted)}
const calculated=new Set()
function estimate(y){
 if(y===2027||calculated.has(y))return
 calculated.add(y)
 const calendar=new Intl.DateTimeFormat('en-u-ca-dangi',{timeZone:'Asia/Seoul',month:'numeric',day:'numeric'})
 const list=[]
 if(y===2026)holidays['2026-06-03']='전국동시지방선거'
 function register(d,name,sub=1){list.push({d,name,sub})}
 Object.entries({'01-01':'신정','03-01':'삼일절','05-01':'노동절','05-05':'어린이날','06-06':'현충일','07-17':'제헌절','08-15':'광복절','10-03':'개천절','10-09':'한글날','12-25':'성탄절'}).forEach(([k,v])=>register(y+'-'+k,v,['신정','현충일'].includes(v)?0:1))
 for(let d=y+'-01-15';d<=y+'-10-15';d=add(d,1)){
 const parts=Object.fromEntries(calendar.formatToParts(date(d)).map(p=>[p.type,p.value]))
 const lunar=parts.month+'/'+parts.day
 if(lunar==='4/8')register(d,'부처님오신날')
 if(['1/1','8/15'].includes(lunar))for(let n=-1;n<=1;n++)register(add(d,n),lunar==='1/1'?'설 연휴':'추석 연휴',2)
 }
 for(const x of list)holidays[x.d]=x.name
 for(const {d,sub} of [...new Map(list.map(x=>[x.d,x])).values()])if(sub&&(dow(d)===0||sub===1&&dow(d)===6||list.filter(x=>x.d===d).length>1&&dow(d)!==6)){
 let next=add(d,1)
 while(holidays[next]||[0,6].includes(dow(next)))next=add(next,1)
 holidays[next]='대체공휴일'
 }
}
