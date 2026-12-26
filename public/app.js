const $=id=>document.getElementById(id),esc=x=>String(x??'').replaceAll('&','&amp;').replaceAll('<','&lt;').replaceAll('"','&quot;').replaceAll('>','&gt;')
const today=new Date().toLocaleDateString('sv-SE',{timeZone:'Asia/Seoul'})
let selected=today,view=0,group=-1,items=[],pool=[],mode=-1
const pages=['오늘 실행','주간','월간','결재 관리','반복 업무']
db.start=today;Object.assign(db,JSON.parse(localStorage.getItem('haru1')||'{}'))
if(!localStorage.getItem('haru1'))localStorage.setItem('haru1',JSON.stringify(db));function save(){localStorage.setItem('haru1',JSON.stringify(db));$('modal').close();render()}
function go(d){selected=d;mode=-1;render()}
function page(i){view=i;go(i===0?today:selected)}
function move(n){go(view>=2?month(selected,n):add(selected,view?7*n:n))}
const btn=(label,action,cls='')=>`<button class="${cls}" onclick="${action}">${label}</button>`
const dayName=d=>md(d)+' ('+week[dow(d)]+')'
const color=g=>'<i class="c'+g+'"></i>'
function matches(t){return group<0||t.g===group||t.also===group}
function due(d){return items.filter(t=>t.d===d)}
function active(d){return items.filter(t=>!t.done&&t.days[0]<=d&&t.d>=d)}
function queue(d){return items.filter(t=>!t.done&&t.next<=d&&(t.type!=='매일'||t.d===d)&&t.d>=add(d,-31)&&(!t.n||t.d>=db.start||d<db.start||t.p))}
function row(t){
 const i=pool.indexOf(t),late=!t.done&&t.next<today
 return `<div class="row ${t.done?'done':''}">${btn(t.done?'✓':t.p?'−':'','advance('+i+')','check')}<button class="detail" onclick="edit(${i})"><small>${color(t.g)}${esc(groups[t.g])} · ${t.type} · 처리 ${md(t.d)}${t.raw!==t.d?' (원래 '+md(t.raw)+')':''}</small><strong>${esc(t.title)}</strong>${t.a?'<progress max="5" value="'+t.p+'"></progress>':''}${t.note?'<small>'+esc(t.note)+'</small>':''}<small class="${late?'late':'accent'}">${t.done?'완료':(late?'지연 · ':'')+md(t.next)+' '+t.steps[t.p]+(t.a?' · '+t.p+'/5':'')}</small></button>${btn('›','edit('+i+')')}</div>`
}
function advance(i){let t=pool[i];if(t.a)return edit(i);db.progress[t.key]=+!t.done;save()}
const empty='<p>해당 업무가 없습니다.</p>'
function block(name,list){return '<h3>'+name+' <em>'+list.length+'</em></h3>'+(list.map(row).join('')||empty)}
function render(){
 groups=db.groups||groups;annual=db.templates||annual;pool=schedule(selected);items=pool.filter(matches)
 const d=selected,m=month(d),end=month(m,1),start=add(d,-dow(d)),year=d.slice(0,4)
 $('jump').value=d
 $('heading').textContent=year+'년 '+ +d.slice(5,7)+'월'+(view===0?' '+ +d.slice(8)+'일 '+week[dow(d)]+'요일':view===1?' · '+md(start)+' – '+md(add(start,6)):'')
 $('nav').innerHTML=pages.map((x,i)=>btn(x,'page('+i+')',view===i?'on':'')).join('')
 $('filters').innerHTML=['전체',...groups].map((x,i)=>btn((i?color(i-1):'')+esc(x),'group='+(i-1)+';mode=-1;render()',group===i-1?'chosen':'')).join('')+(year!=='2027'&&m!=='2026-12-01'?'<small>공휴일 예상치 · 휴무일 확인 필요</small>':'')
 const lists=[queue(d).filter(t=>t.next<d),queue(d).filter(t=>t.next===d),active(d).filter(t=>[1,2].includes(t.p)),due(d).filter(t=>t.done)]
 const titles=['미처리 · 최근 31일','오늘 할 일','결재 대기','처리 완료']
 if(d!==today)titles[1]='선택일 할 일'
 $('metrics').innerHTML=lists.map((l,i)=>btn(titles[i]+'<b>'+l.length+'</b>','mode=mode==='+i+'?-1:'+i+';render()',mode===i?'selected':'')).join('')
 const forecast=(from,n)=>Array.from({length:n},(_,i)=>{
 const day=add(from,i),tasks=items.filter(t=>!t.done&&t.days.slice(t.p).includes(day)),count=tasks.length
 return btn('<strong>'+dayName(day)+'</strong><span class="meter"><u style="width:'+Math.min(count*4,100)+'%"></u></span>'+count+'건', "view=0;go('"+day+"')",'forecast')
 }).join('')
 let html=''
 if(mode>=0)html=block(titles[mode],lists[mode])
 else if(view===0){
 const q=queue(d)
 html=overview(d)+block('먼저 처리할 일',q.filter(t=>t.type!=='매일'&&t.d<=d))+block('사전 준비 · 결재',q.filter(t=>t.d>d))+block('일일 루틴',due(d).filter(t=>t.type==='매일'))+block('완료한 업무',lists[3].filter(t=>t.type!=='매일'))
 }else if(view===1){
 for(let i=0;i<7;i++){
 const day=add(start,i)
 html+='<details '+(day===d?'open':'')+'><summary>'+dayName(day)+' '+esc(holidays[day]||'')+' · 처리 '+due(day).length+'건 · 준비 '+active(day).filter(t=>t.d>day).length+'건</summary>'+btn('이 날짜 선택',"go('"+day+"')")+block('처리',due(day))+block('준비 기간',active(day).filter(t=>t.d>day))+'</details>'
 }
 }else if(view===2){
 html='<div class="legend">처리일 기준 · <span>준비 시작</span> · 날짜를 눌러 상세 보기</div><div class="grid">'+[...week].map(w=>'<b>'+w+'</b>').join('')
 for(let x=add(m,-dow(m));x<end||dow(x);x=add(x,1)){
 const all=due(x),special=all.filter(t=>t.type!=='매일'),prep=active(x).filter(t=>t.a&&t.days[0]===x),holiday=db.off.includes(x)?'휴무':db.work.includes(x)?'':holidays[x]
 html+=btn('<b>'+ +x.slice(8)+'</b> <small>'+esc(holiday||'')+'</small>'+special.slice(0,2).map(t=>'<div class="tag c'+t.g+'">'+(t.done?'✓ ':'')+esc(t.title)+'</div>').join('')+(all.length>Math.min(2,special.length)?'<small>+'+(all.length-Math.min(2,special.length))+'건</small>':'')+(prep.length?'<div class="prep">준비 '+prep.length+'</div>':''),"go('"+x+"')",'cell '+(x===d?'focus ':'')+(x===today?'now ':'')+(x<m||x>=end?'muted ':'')+(off(x)?'red':''))
 }
 html+='</div>'
 }else if(view===3){
 const list=items.filter(t=>t.a&&t.d>=m&&t.days[0]<end)
 ;['과장 결재','이사장 결재','엑셀 작성','최종 확인','처리 · 증빙','완료'].forEach((name,i)=>html+=block(name,list.filter(t=>t.p===[1,2,0,3,4,5][i])))
 }else html='<h3>반복 업무 관리</h3><p>여기서 수정하면 모든 회차에 적용됩니다. 개별 수정한 회차는 유지됩니다.</p>'+rules().map((t,i)=>matches(t)?btn(color(t.g)+(t.daily?'매일':'매월 '+(t.n===31?'말일':t.n+'일'))+'　'+esc(t.title)+'　›','edit(-1,'+i+')','rule'):'').join('')
 $('board').innerHTML=(!db.tasks.length?'<h2>업무를 등록해 시작하세요</h2><p>처음이라면 초기자료 파일을 불러오거나 직접 업무를 추가하세요.</p>'+btn('초기자료 불러오기',"settings();$('restore').click()",'primary')+btn('＋ 업무 추가','edit()'):'')+html
 const yearTasks=db.annual[m]??annual[+m.slice(5,7)-1].split(/ · | \/ /).filter(Boolean)
 const annualBox='<h3>이달의 연간 업무</h3>'+yearTasks.map((v,i)=>'<div class="bar">'+btn(db.progress[m+i]?'✓':'',"toggleYear("+i+")",'check')+btn(esc(v),'annualEdit('+i+')',db.progress[m+i]?'strike':'')+'</div>').join('')+btn('＋ 항목 추가','annualEdit(-1)','accent')
 $('side').innerHTML=(view===2||view===1?block(dayName(d)+' 처리',due(d))+block('준비 중',active(d).filter(t=>t.d>d)):'')+'<h3>앞으로 7일</h3><p>미완료 단계별 예정 건수</p>'+forecast(add(d,1),7)+annualBox
}
function toggleYear(i){let k=month(selected)+i;db.progress[k]=+!db.progress[k];save()}
function annualEdit(i){const m=month(selected),list=db.annual[m]??annual[+m.slice(5,7)-1].split(/ · | \/ /).filter(Boolean),v=prompt('업무명 · 비우면 삭제',list[i]||'');if(v===null)return
 if(i<0&&v.trim())list.push(v.trim());else if(i>=0){if(v.trim())list[i]=v.trim();else{list.splice(i,1);for(let j=i;j<list.length;j++)db.progress[m+j]=db.progress[m+(j+1)]||0;delete db.progress[m+list.length]}}
 db.annual[m]=list;save()}



function overview(d){
 const all=due(d),done=all.filter(t=>t.done).length
 const candidates=items.filter(t=>t.a&&!t.done&&t.next>d&&t.next<=add(d,7))
 const next=candidates[0]
 return '<div class="overview"><strong>처리 진행률　'+done+' / '+all.length+'건</strong><progress value="'+done+'" max="'+(all.length||1)+'"></progress>'+
 (next?btn('다음 일정　'+dayName(next.next)+' · '+esc(next.title)+' › '+next.steps[next.p]+(candidates.filter(t=>t.next===next.next).length>1?' 외 '+(candidates.filter(t=>t.next===next.next).length-1)+'건':''),'edit('+pool.indexOf(next)+')'):'')+'</div>'
}
