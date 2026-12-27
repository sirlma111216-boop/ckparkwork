$('modal').addEventListener('close',()=>{if(!$('modal').open)$('modal').replaceChildren()})
function show(title,html){
 const dlg=$('modal')
 dlg.innerHTML='<div class="bar"><h2>'+title+'</h2><span class="grow"></span>'+btn('✕',"$('modal').close()")+'</div>'+html
 dlg.showModal()
}
function newFor(g){addOn(selected,g)}
function addOn(d,g=-1){edit(-1,-1,d,g)}
function edit(i=-1,r=-1,day=selected,site=group){
 const rule=r>=0,t=rule?rules()[r]:pool[i]||{raw:day,g:Math.max(site,0)},fresh=i<0&&!rule
 if(t.checkKey)return ExcelDesk.review(t.checkKey)
 let p=t.p||0
 show(fresh?'새 업무':rule?'반복 규칙 수정':'업무 상세',`<form id="form">
 ${t.sheetKeys?ExcelDesk.stageInfo(t):''}
 <label>업무명<input id="title" required maxlength="180" value="${esc(t.title)}"></label>
 <div class="bar"><label>업무 구분<select id="category">${[2,1,3,0].map(j=>'<option value="'+j+'" '+(j===t.g?'selected':'')+'>'+esc(groups[j])+'</option>').join('')}${fresh?'<option value="all">사업장별 3건으로 추가</option>':''}</select></label>
 ${rule?(t.daily?'매 영업일':'<label>'+(t.yearMonth?'매년 '+t.yearMonth+'월':'매월')+' 기준일 (31 = 말일)<input id="num" type="number" min="1" max="31" required value="'+t.n+'"></label>'):'<label>기준일<input type="date" min="1901-01-01" max="9998-12-31" required id="raw" value="'+esc(t.raw)+'"></label>'}</div>
 ${fresh?'<label>반복<select id="repeat"><option>한 번만</option><option>매 영업일</option><option>매월 같은 날</option><option>매월 말일</option><option>매년 같은 날</option></select></label>':''}
 <label><input type="checkbox" id="approval" ${t.a?'checked':''}> 자금·인사 결재 필요 (5영업일 전 시작)</label>
 <p id="scheduleHint">반복 업무는 주말과 휴무일을 피해 배정합니다.</p>
 <div id="steps"></div><p id="stage-hint" role="status"></p>
 <label>메모<textarea id="note" rows="3" placeholder="준비 자료, 연락처, 다음에 할 일 등">${esc(t.note)}</textarea></label>
 <p>${rule?'전체 반복 규칙을 변경합니다.':fresh?'':'이 회차만 변경합니다.'}</p>
 <div class="bar">${fresh?'':'<button type="button" class="late" id="remove">삭제</button>'}<span class="grow"></span><button class="primary">저장</button></div></form>`)
 if(t.type==='엑셀'){
   $('category').disabled=true
   $('approval').disabled=true
   $('raw').disabled=true
   $('remove').textContent='결재 일정 해제'
 }
 function dates(){
   const raw=$('raw').value||day
   const rep=fresh?$('repeat').selectedIndex:t.type==='추가'?0:2
   if(!/^\d{4}-\d{2}-\d{2}$/.test(raw))return {d:day,keyDay:day,rep}
   for(let i=-1;i<=1;i++)estimate(+raw.slice(0,4)+i)
   const nominal=rep===3?add(month(raw,1),-1):raw
   const d=!rep?raw:rep===1?nextBusinessDay(raw):before(nominal)
   return {d,keyDay:rep===1?d:month(raw),rep}
 }
 function timeline(){
 if(rule)return
 const {d,rep}=dates(),a=$('approval').checked
 const days=stepDates(d,a)
 $('stage-hint').textContent=a?
   (p===4?'모든 단계를 선택했습니다. 저장하면 완료로 기록됩니다.':(p?'선택한 단계까지 저장할 수 있습니다. ':'')+'다음은 '+md(days[p])+' '+approvalSteps[p]+'입니다.')+
   ' 실제로 마친 단계만 차례로 눌러 저장하세요. 체크해도 결재 요청이나 송금이 실행되지 않습니다.':
   p?'저장하면 완료로 기록됩니다. 완료를 다시 누르면 취소됩니다.':'업무를 마쳤다면 완료를 누른 뒤 저장하세요.'
 $('scheduleHint').textContent=(!rep?'일회성 업무는 선택한 날짜에 표시됩니다.':rep===1?'매 영업일에 표시됩니다.':'주말과 휴무일은 직전 영업일로 조정됩니다.')+' 처리일 '+d
 $('steps').innerHTML=(a?approvalSteps:['완료']).map((s,j)=>'<button class="step '+(p>j?'finished':p===j?'current':'')+'" type="button"><b>'+(p>j?'✓':j+1)+'</b> '+s+'<span>'+dayName(days[j])+'</span></button>').join('')
 document.querySelectorAll('.step').forEach((el,j)=>{
   el.setAttribute('aria-pressed',String(p>j))
   el.onclick=()=>{
     if(j>p)return alert('먼저 '+approvalSteps[p]+' 단계를 마친 뒤 체크하세요.')
     if(j<p-1&&!confirm('선택한 단계부터 이후 완료 기록도 함께 취소할까요?'))return
     p=p>j?j:j+1;timeline()
   }
 })
 }
 timeline()
 if(!rule){$('approval').onchange=()=>{p=0;timeline()};$('raw').onchange=timeline;if(fresh)$('repeat').onchange=timeline}
 if(!fresh)$('remove').onclick=()=>{
 if(t.type==='엑셀'){
   if(!confirm('이달의 자동 결재 일정만 해제할까요? 등록한 자료와 확인 일정은 유지됩니다.'))return
   db.xplan[t.sheetKeys[0]].due=''
   save();return
 }
 if(!confirm(rule?'모든 회차의 반복을 삭제할까요?':'이 업무를 삭제할까요?'))return
 if(rule){db.rules[t.id]={deleted:true};for(const key in db.edits)if(key.endsWith(':'+t.id))delete db.edits[key]}
 else if(t.type==='추가'){db.tasks=db.tasks.filter(x=>x.id!==t.id);delete db.edits[t.key];delete db.progress[t.key];delete db.completedOn[t.key]}
 else db.edits[t.key]={deleted:true}
 save()
 }
 $('form').onsubmit=e=>{
 e.preventDefault()
 const allSites=$('category').value==='all'
 const data={title:$('title').value.trim(),g:allSites?0:+$('category').value,a:$('approval').checked,note:$('note').value}
 if(!data.title)return alert('업무명을 입력하세요.')
 if(rule){if(!t.daily)data.n=+$('num').value;db.rules[t.id]=data}
 else{
 data.raw=$('raw').value
 const {d,keyDay,rep}=dates()
 const completed=seoulDay()
 if(fresh){
 if(rep===1)data.daily=true
 if(rep===4)data.yearMonth=+data.raw.slice(5,7)
 if(rep>=2)data.n=rep===3?31:+data.raw.slice(8)
 for(const g of allSites?[2,1,3]:[data.g]){
   const id=crypto.randomUUID()
   db.tasks.push({...data,g,id})
   stepProgress(rep?keyDay+':'+id:id,p,completed)
 }
 selected=d;mode=-1;group=-1
 }else{
   db.edits[t.key]=data;stepProgress(t.key,p,completed)
   if(data.raw!==t.raw)selected=d
   if(group!==data.g)group=-1
   if(p!==t.p||data.raw!==t.raw)mode=-1
 }
 }
 save()
 if(fresh&&view===2)document.getElementById('month-day-'+selected)?.scrollIntoView({block:'start'})
 }
}
function settings(){
 const y=selected.slice(0,4)
 show('설정 · 백업',`<p>Cloudflare D1에 저장합니다. 다른 기기의 변경은 화면을 다시 열거나 15초마다 반영됩니다.</p>
 ${btn('백업 내려받기','backup()','primary')} ${btn('복원',"$('restore').click()")}<input hidden type="file" accept=".json" id="restore">
 <p class="late">이 주소는 공개되어 있습니다. 입력한 내용은 누구나 읽고 변경할 수 있습니다.</p>
 ${btn('이전 브라우저 기록 내려받기','localBackup()')}
 <label>미처리 집계 시작일 (월 반복 업무)<input type="date" value="${esc(db.start)}" onchange="if(value){db.start=value;save()}"></label><h3>업무 구분 이름</h3>${groups.map((g,i)=>btn(esc(g),'renameGroup('+i+')')).join('')}<h3>휴무일 관리</h3><p>주말은 항상 제외합니다. 날짜를 선택해 휴무일을 추가하거나 취소하세요.</p><div class="bar"><input type="date" id="holiday" value="${selected}">${btn('휴무 전환','toggleOff()')}</div><p>${y}년 · 2028년부터 예상 공휴일입니다.</p>${[...new Set([...Object.keys(holidays),...db.off])].sort().filter(d=>d.startsWith(y)).map(d=>'<p>'+esc(d)+'　'+esc(holidays[d]||'추가 휴무')+(db.work.includes(d)?' (해제)':'')+'</p>').join('')}`)
 $('restore').onchange=async e=>{
 try{const obj=JSON.parse(await e.target.files[0].text())
 const restored={start:today,groups:db.groups,templates:db.templates,payments:db.payments,guides:db.guides,...obj}
 if(!validBackup(restored))throw Error()
 if(confirm('모든 기기의 기록을 백업 내용으로 교체할까요? 기존 자료를 먼저 백업해 주세요.')){const old=db;try{db=upgradeBackup(restored);render();save()}catch(err){db=old;render();throw err}}
 }catch{alert('백업 파일을 확인하세요.')}}
}
function toggleOff(){
 const d=$('holiday').value;if(!d||[0,6].includes(dow(d)))return alert('평일을 선택하세요.')
 estimate(+d.slice(0,4))
 const list=holidays[d]?db.work:db.off
 if(list.includes(d))list.splice(list.indexOf(d),1);else list.push(d)
 selected=d;save();settings()
}
function backup(){downloadData(db,'채경-Workspace')}
function downloadData(obj,name){const a=document.createElement('a');a.href=URL.createObjectURL(new Blob([JSON.stringify(obj)],{type:'application/json'}));a.download=name+'-'+today+'.json';a.click();setTimeout(()=>URL.revokeObjectURL(a.href),1000)}


function renameGroup(i){const v=prompt('구분 이름',groups[i]);if(v?.trim()){groups[i]=v.trim();db.groups=groups;save();settings()}}
