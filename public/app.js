const $=id=>document.getElementById(id),esc=x=>String(x??'').replaceAll('&','&amp;').replaceAll('<','&lt;').replaceAll('"','&quot;').replaceAll('>','&gt;')
const seoulDay=()=>new Date().toLocaleDateString('sv-SE',{timeZone:'Asia/Seoul'})
let today=seoulDay()
let selected=today,view=0,group=-1,items=[],pool=[],mode=-1
// A workstation can stay open overnight. Follow today only on a calendar
// already showing it, leaving historical views and workbook dates intact.
function rollCalendarDay(){
 const day=seoulDay()
 if(today===day)return false
 if(view<=2&&selected===today){selected=day;mode=-1}
 today=day
 return true
}
const pages=['오늘 실행','주간','월간','결재 관리','반복 업무','업무 대장','엑셀 자료']
function go(d){selected=d;mode=-1;render()}
let approvalDue=false
function page(i){approvalDue=false;view=i;go(selected);window.scrollTo(0,0)}
function openApprovalQueue(){view=3;approvalDue=true;go(selected);window.scrollTo(0,0)}
const mobileTabs=['오늘','주간','월간','결재','반복','대장','엑셀']
const symbols=[
 'M9 5H5a2 2 0 0 0-2 2v12a2 2 0 0 0 2 2h14a2 2 0 0 0 2-2V7a2 2 0 0 0-2-2h-4M9 3h6v4H9zM8 14l3 3 5-6',
 'M4 4h16a1 1 0 0 1 1 1v14a1 1 0 0 1-1 1H4a1 1 0 0 1-1-1V5a1 1 0 0 1 1-1M3 9h18M9 9v11M15 9v11',
 'M4 5h16a1 1 0 0 1 1 1v14a1 1 0 0 1-1 1H4a1 1 0 0 1-1-1V6a1 1 0 0 1 1-1M8 3v4m8-4v4M3 10h18M8 14h1m3 0h1m3 0h1M8 17h1m3 0h1',
 'M14 3H5v18h14V8l-5-5ZM14 3v6h5M8 14l3 3 5-5',
 'M3 10V8a3 3 0 0 1 3-3h14l-3-3m3 3-3 3M21 14v2a3 3 0 0 1-3 3H4l3 3m-3-3 3-3',
 'M5 3h14a1 1 0 0 1 1 1v16a1 1 0 0 1-1 1H5a1 1 0 0 1-1-1V4a1 1 0 0 1 1-1M8 3v18M12 8h5m-5 5h4',
 'M4 3h16v18H4zM4 8h16M10 8v13M4 14h16'
]
function tabButton(name,i){
 return '<button aria-label="'+name+'" '+(view===i?'aria-current="page" class="on"':'')+' onclick="page('+i+')"><span class="wide">'+name+'</span><span class="phone"><svg viewBox="0 0 24 24" aria-hidden="true"><path d="'+symbols[i]+'"/></svg>'+mobileTabs[i]+'</span></button>'
}
function move(n){go(approvalDue&&view===3?add(selected,n):view>=2?month(selected,n):add(selected,view?7*n:n))}
const btn=(label,action,cls='')=>`<button class="${cls}" onclick="${action}">${label}</button>`
const dayName=d=>md(d)+' ('+week[dow(d)]+')'
const color=g=>'<i class="c'+g+'"></i>'
function matches(t){return group<0||t.g===group||t.also===group}
function due(d){return items.filter(t=>t.d===d)}
function completed(d){return items.filter(t=>t.done&&(t.d===d||db.completedOn[t.key]?.[t.steps.length-1]===d))}
function active(d){return items.filter(t=>!t.done&&t.days[0]<=d&&t.d>=d)}
function queue(d,source=items){return source.filter(t=>!t.done&&t.next<=d&&(t.type!=='매일'||t.d===d)&&t.d>=add(d,-31)&&(!t.n||t.d>=db.start||d<db.start||t.p))}
function row(t){
 const i=pool.indexOf(t),late=!t.done&&t.next<today
 return `<div class="row ${t.done?'done':''}"><button aria-label="${esc(t.title)} ${t.a?'단계 보기':t.done?'완료 취소':'완료'}" class="check" onclick="advance(${i})">${t.done?'✓':t.p?'−':''}</button><button class="detail" onclick="edit(${i})"><small>${color(t.g)}${esc(groups[t.g])} · ${esc(t.type)} · 처리 ${md(t.d)}${t.raw!==t.d?' (원래 '+md(t.raw)+')':''}</small><strong>${esc(t.title)}</strong>${t.sheetKeys?'<small class="xl-warn">'+esc(SheetPlan.summary(t))+'</small>':''}${t.a?'<progress max="'+t.steps.length+'" value="'+t.p+'"></progress>':''}${t.note?'<small class="memo">'+esc(t.note)+'</small>':''}<small class="${late?'late':'accent'}">${t.done?((db.completedOn[t.key]?.[t.p-1]?md(db.completedOn[t.key][t.p-1])+' ':'')+'완료'):(late?'지연 · ':'')+md(t.next)+' '+(t.a?t.steps[t.p]:'처리 예정')+(t.a?' · '+t.p+'/'+t.steps.length:'')}</small></button>${btn('›','edit('+i+')','wide')}</div>`
}
function advance(i){let t=pool[i];if(t.a||t.checkKey)return edit(i);stepProgress(t.key,+!t.done,seoulDay());save()}
const empty='<p>해당 업무가 없습니다.</p>'
function block(name,list){return '<h3>'+name+' <em>'+list.length+'</em></h3>'+(list.map(row).join('')||empty)}
const expandedStages=new Set()
function toggleStage(button,stage){
 const open=!expandedStages.has(stage)
 if(open)expandedStages.add(stage)
 else expandedStages.delete(stage)
 button.setAttribute('aria-expanded',String(open))
}
function approvalSection(name,stage,list){
 const heading=name+' <em>'+list.length+'</em>'
 return '<section class="approval-stage"><h3 class="wide">'+heading+'</h3>'+
  '<button class="phone stage-label" onclick="toggleStage(this,'+stage+')" aria-expanded="'+expandedStages.has(stage)+'" aria-controls="stage-'+stage+'">'+heading+'</button>'+
  '<div id="stage-'+stage+'">'+(list.map(row).join('')||empty)+'</div></section>'
}
function render(){
 groups=db.groups||groups;annual=db.templates||annual;pool=schedule(selected);items=pool.filter(matches)
 const d=selected,m=month(d),end=month(m,1),start=add(d,-dow(d)),year=d.slice(0,4)
 $('jump').value=d
 $('heading').textContent=year+'년 '+ +d.slice(5,7)+'월'+(view===0?' '+ +d.slice(8)+'일 '+week[dow(d)]+'요일':view===1?' · '+md(start)+' – '+md(add(start,6)):'')
 document.body.dataset.view=view
 const phoneDate=view===1?md(start)+' – '+md(add(start,6)):+d.slice(5,7)+'월'+(view===0?' '+ +d.slice(8)+'일 ('+week[dow(d)]+')':'')
 $('heading').innerHTML='<span class="wide">'+esc($('heading').textContent)+'</span><span class="phone"><small>'+year+'년</small>'+phoneDate+' <span class="caret">⌄</span></span>'
 $('nav').innerHTML=pages.map(tabButton).join('')
 $('filters').innerHTML=[-1,2,1,3,0].map(g=>btn(g<0?'전체':color(g)+esc(groups[g]),'group='+g+';mode=-1;render()',group===g?'chosen':'')).join('')+(year!=='2027'&&m!=='2026-12-01'?'<small>공휴일 예상치 · 휴무일 확인 필요</small>':'')
 const dueNow=queue(d)
 const lists=[dueNow.filter(t=>t.next<d),dueNow,active(d).filter(t=>[1,2].includes(t.p)),completed(d)]
 const titles=['기한 지남 · 최근 31일','오늘까지 할 일','결재 대기 · 예정 포함','처리 완료']
 if(d!==today)titles[1]='선택일까지 할 일'
 const compactTitles=['기한 지남',d===today?'오늘까지':'선택일까지','결재 예정','완료']
 $('metrics').innerHTML=lists.map((l,i)=>btn('<span class="wide">'+titles[i]+'</span><span class="phone">'+compactTitles[i]+'</span><b>'+l.length+'</b>','mode=mode==='+i+'?-1:'+i+';render()',mode===i?'selected':'')).join('')
 $('metrics').classList.toggle('filtering',mode>=0)
 const forecast=(from,n)=>Array.from({length:n},(_,i)=>{
 const day=add(from,i),tasks=items.filter(t=>!t.done&&t.days.slice(t.p).includes(day)),count=tasks.length
 return btn('<strong>'+dayName(day)+'</strong><span class="meter"><u style="width:'+Math.min(count*4,100)+'%"></u></span>'+count+'건', "view=0;go('"+day+"')",'forecast')
 }).join('')
 let html=''
 const descriptions=['최근 31일 중 다음 단계의 기한이 지난 업무입니다.','기한이 지난 업무를 포함합니다. 업무별로 가장 먼저 할 단계가 표시됩니다.','준비가 끝나고 과장 또는 이사장 결재를 기다리는 업무입니다. 다음 결재가 나중에 예정된 건도 포함합니다.','']
 const filtered=mode>=0?(descriptions[mode]?'<p class="approval-help">'+descriptions[mode]+'</p>':'')+block(titles[mode],lists[mode]):null
 if(view===0)html=dailyView(d,filtered)
 else if(filtered!==null)html=filtered
 else if(view===1){
 for(let i=0;i<7;i++){
 const day=add(start,i)
 html+='<details '+(day===d?'open':'')+'><summary>'+dayName(day)+' '+esc(holidayName(day))+' · 처리 '+due(day).length+'건 · 준비 '+active(day).filter(t=>t.d>day).length+'건</summary>'+btn('이 날짜 선택',"go('"+day+"')")+btn('＋ 업무 추가',"addOn('"+day+"',group)",'accent')+block('처리',due(day))+block('준비 기간',active(day).filter(t=>t.d>day))+'</details>'
 }
 }else if(view===2){
 html=monthlyCalendar(d)
 }else if(view===3){
 const pending=queue(d).filter(t=>t.a)
 const list=approvalDue?pending:items.filter(t=>t.a&&t.d>=m&&t.days[0]<end)
 html='<div class="bar approval-scope">'+btn(md(d)+'까지 미완료 '+pending.length+'건','openApprovalQueue()',approvalDue?'primary':'')+
 btn(+d.slice(5,7)+'월 전체','page(3)',approvalDue?'':'primary')+btn('오늘 실행으로','page(0)')+btn('하루 마감','DayClose.open()','accent')+'</div>'+
 '<p class="approval-help">'+(approvalDue?'최근 31일 미처리와 선택일까지 할 다음 단계입니다. ':'진행 단계별로 모은 한 달 일정입니다. ')+
 '업무를 열어 실제로 마친 단계만 누르고 저장하세요. 결재 요청과 송금은 직접 진행하세요.</p>'
 const stages=[...approvalSteps,'완료']
 if(approvalDue&&!list.length)html+='<p>선택일까지 남은 준비·결재·처리 단계가 없습니다.</p>'
 for(const step of [1,2,0,3,4]){
   const rows=list.filter(t=>t.p===step)
   if(!approvalDue||rows.length)html+=approvalSection(stages[step],step,rows)
 }
 }else if(view===5)html=registerView()
 else if(view===6)html=ExcelDesk.viewBox()
 else html='<h3>반복 업무 관리</h3><p>여기서 수정하면 모든 회차에 적용됩니다. 개별 수정한 회차는 유지됩니다.</p>'+rules().map((t,i)=>matches(t)?btn(color(t.g)+(t.daily?'매일':(t.yearMonth?'매년 '+t.yearMonth+'월 ':'매월 ')+(t.n===31?'말일':t.n+'일'))+'　'+esc(t.title)+'　›','edit(-1,'+i+')','rule'):'').join('')
 $('board').innerHTML=(view===1||view===2?ExcelDesk.reminders(d):'')+html
 if(typeof StartGuide!=='undefined')StartGuide.update()
 const yearTasks=db.annual[m]??annual[+m.slice(5,7)-1].split(/ · | \/ /).filter(Boolean)
 const annualBox='<h3>이달의 연간 업무</h3>'+yearTasks.map((v,i)=>'<div class="bar">'+btn(db.progress[m+i]?'✓':'',"toggleYear("+i+")",'check')+btn(esc(v),'annualEdit('+i+')',db.progress[m+i]?'strike':'')+'</div>').join('')+btn('＋ 항목 추가','annualEdit(-1)','accent')
 const holiday=holidayName(d)
 const dayTitle=dayName(d)+(holiday?' · '+esc(holiday):'')
 const agenda=block(dayTitle+' 처리',due(d))+block('준비 중',active(d).filter(t=>t.d>d))
 $('side').innerHTML=(view===1?'<div class="agenda">'+agenda+'</div>':'')+'<h3>앞으로 7일</h3><p>미완료 단계별 예정 건수</p>'+forecast(add(d,1),7)+annualBox
}
function toggleYear(i){let k=month(selected)+i;db.progress[k]=+!db.progress[k];save()}
function annualEdit(i){const m=month(selected),list=db.annual[m]??annual[+m.slice(5,7)-1].split(/ · | \/ /).filter(Boolean),v=prompt('업무명 · 비우면 삭제',list[i]||'');if(v===null)return
 if(i<0&&v.trim())list.push(v.trim());else if(i>=0){if(v.trim())list[i]=v.trim();else{list.splice(i,1);for(let j=i;j<list.length;j++)db.progress[m+j]=db.progress[m+(j+1)]||0;delete db.progress[m+list.length]}}
 db.annual[m]=list;save()}



function overview(d){
 const all=due(d),done=all.filter(t=>t.done).length
 const candidates=items.filter(t=>t.a&&!t.done&&t.next>d&&t.next<=add(d,7))
 const next=candidates[0]
 const remaining=queue(d).filter(t=>t.a)
 return '<div class="overview"><strong>'+md(d)+' 처리일 기준　'+done+' / '+all.length+'건</strong><progress value="'+done+'" max="'+(all.length||1)+'"></progress>'+
 (remaining.length?btn('준비·결재·처리 미완료 '+remaining.length+'건 ›','openApprovalQueue()','late'):'')+
 (next?btn('다음 일정　'+dayName(next.next)+' · '+esc(next.title)+' › '+next.steps[next.p]+(candidates.filter(t=>t.next===next.next).length>1?' 외 '+(candidates.filter(t=>t.next===next.next).length-1)+'건':''),'edit('+pool.indexOf(next)+')'):'')+'</div>'
}
