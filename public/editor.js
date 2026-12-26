function show(title,html){
 const dlg=$('modal')
 dlg.innerHTML='<div class="bar"><h2>'+title+'</h2><span class="grow"></span>'+btn('✕',"$('modal').close()")+'</div>'+html
 dlg.showModal()
}
function edit(i=-1,r=-1){
 const rule=r>=0,t=rule?rules()[r]:pool[i]||{raw:selected,g:Math.max(group,0)},fresh=i<0&&!rule
 let p=t.p||0
 show(fresh?'새 업무':rule?'반복 규칙 수정':'업무 상세',`<form id="form">
 <label>업무명<input id="title" required maxlength="180" value="${esc(t.title)}"></label>
 <div class="bar"><label>업무 구분<select id="category">${groups.map((g,j)=>'<option '+(j===t.g?'selected':'')+'>'+esc(g)+'</option>').join('')}</select></label>
 ${rule?(t.daily?'매 영업일':'<label>'+(t.yearMonth?'매년 '+t.yearMonth+'월':'매월')+' 기준일 (31 = 말일)<input id="num" type="number" min="1" max="31" required value="'+t.n+'"></label>'):'<label>기준일<input type="date" min="1901-01-01" max="9998-12-31" required id="raw" value="'+esc(t.raw)+'"></label>'}</div>
 ${fresh?'<label>반복<select id="repeat"><option>한 번만</option><option>매 영업일</option><option>매월 같은 날</option><option>매월 말일</option><option>매년 같은 날</option></select></label>':''}
 <label><input type="checkbox" id="approval" ${t.a?'checked':''}> 자금·인사 결재 필요 (5영업일 전 시작)</label>
 <p>주말과 휴무일은 직전 영업일로 조정됩니다.</p>
 <div id="steps"></div>
 <label>메모<textarea id="note" rows="3" placeholder="준비 자료, 연락처, 다음에 할 일 등">${esc(t.note)}</textarea></label>
 <p>${rule?'전체 반복 규칙을 변경합니다.':fresh?'':'이 회차만 변경합니다.'}</p>
 <div class="bar">${fresh?'':'<button type="button" class="late" id="remove">삭제</button>'}<span class="grow"></span><button class="primary">저장</button></div></form>`)
 function timeline(){
 if(rule)return
 const d=before($('raw').value||selected),a=$('approval').checked
 $('steps').innerHTML=(a?['엑셀·지출결의서 작성','과장 결재','이사장 결재','잔액·자료 최종 확인','처리 및 증빙 확인']:['완료']).map((s,j)=>'<button class="step '+(p>j?'finished':p===j?'current':'')+'" type="button"><b>'+(p>j?'✓':j+1)+'</b> '+s+'<span>'+dayName(before(d,a?[5,3,2,1,0][j]:0))+'</span></button>').join('')
 document.querySelectorAll('.step').forEach((el,j)=>el.onclick=()=>{if(j>p)return alert('앞 단계를 먼저 완료하세요.');p=p>j?j:j+1;timeline()})
 }
 timeline()
 if(!rule){$('approval').onchange=()=>{p=0;timeline()};$('raw').onchange=timeline}
 if(!fresh)$('remove').onclick=()=>{
 if(!confirm(rule?'모든 회차의 반복을 삭제할까요?':'이 업무를 삭제할까요?'))return
 if(rule){db.rules[t.id]={deleted:true};for(const key in db.edits)if(key.endsWith(':'+t.id))delete db.edits[key]}
 else if(t.type==='추가'){db.tasks=db.tasks.filter(x=>x.id!==t.id);delete db.edits[t.key];delete db.progress[t.key]}
 else db.edits[t.key]={deleted:true}
 save()
 }
 $('form').onsubmit=e=>{
 e.preventDefault()
 const data={title:$('title').value.trim(),g:$('category').selectedIndex,a:$('approval').checked,note:$('note').value}
 if(!data.title)return alert('업무명을 입력하세요.')
 if(rule){if(!t.daily)data.n=+$('num').value;db.rules[t.id]=data}
 else{
 data.raw=$('raw').value
 if(fresh){
 const rep=$('repeat').selectedIndex,id=crypto.randomUUID()
 data.id=id
 if(rep===1)data.daily=true
 if(rep===4)data.yearMonth=+data.raw.slice(5,7)
 if(rep>=2)data.n=rep===3?31:+data.raw.slice(8)
 db.tasks.push(data)
 db.progress[rep===1?data.raw+':'+id:rep?month(data.raw)+':'+id:id]=p
 selected=rep===1?data.raw:before(rep===3?add(month(data.raw,1),-1):data.raw);mode=-1;group=-1
 }else{db.edits[t.key]=data;db.progress[t.key]=p}
 }
 save()
 }
}
function settings(){
 const y=selected.slice(0,4)
 show('설정 · 백업',`<p>Cloudflare D1에 저장합니다. 다른 기기의 변경은 화면을 다시 열거나 15초마다 반영됩니다.</p>
 ${btn('백업 내려받기','backup()','primary')} ${btn('복원',"$('restore').click()")}<input hidden type="file" accept=".json" id="restore">
 <p>개인 전용 링크로 열었던 기기에서만 업무를 볼 수 있습니다. 공용 기기에서는 사용 후 연결을 해제하세요.</p>
 ${btn('이 기기 연결 해제','disconnect()','late')} ${btn('이전 브라우저 기록 내려받기','localBackup()')}
 <label>미처리 집계 시작일 (월 반복 업무)<input type="date" value="${esc(db.start)}" onchange="if(value){db.start=value;save()}"></label><h3>업무 구분 이름</h3>${groups.map((g,i)=>btn(esc(g),'renameGroup('+i+')')).join('')}<h3>휴무일 관리</h3><p>주말은 항상 제외합니다. 날짜를 선택해 휴무일을 추가하거나 취소하세요.</p><div class="bar"><input type="date" id="holiday" value="${selected}">${btn('휴무 전환','toggleOff()')}</div><p>${y}년 · 2028년부터 예상 공휴일입니다.</p>${[...new Set([...Object.keys(holidays),...db.off])].sort().filter(d=>d.startsWith(y)).map(d=>'<p>'+esc(d)+'　'+esc(holidays[d]||'추가 휴무')+(db.work.includes(d)?' (해제)':'')+'</p>').join('')}`)
 $('restore').onchange=async e=>{
 try{const obj=JSON.parse(await e.target.files[0].text())
 const restored={start:today,groups:db.groups,templates:db.templates,payments:db.payments,guides:db.guides,...obj}
 if(!validBackup(restored))throw Error()
 if(confirm('모든 기기의 기록을 백업 내용으로 교체할까요? 기존 자료를 먼저 백업해 주세요.')){const old=db;try{db=restored;render();save()}catch(err){db=old;render();throw err}}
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
