// Display preferences stay in this browser, separate from shared task progress.
const closedPrepDays = new Set()
try {
  const dates = JSON.parse(localStorage.getItem('workspace.closedPrepDays') || '[]')
  if (Array.isArray(dates)) dates.forEach(date => closedPrepDays.add(date))
} catch {}

function setPrepOpen(panel, open) {
  const date = panel.dataset.date
  if (open) closedPrepDays.delete(date)
  else closedPrepDays.add(date)
  panel.querySelector('.month-prep-toggle').setAttribute('aria-expanded', String(open))
  panel.querySelector('.month-prep-list').hidden = !open
}

function toggleMonthPrep(button) {
  const calendar = button.closest('.full-month')
  const panel = button.closest('.month-prep')
  const all = calendar.querySelector('.month-prep-all')
  if (panel) {
    setPrepOpen(panel, button.getAttribute('aria-expanded') !== 'true')
  } else {
    const open = !calendar.querySelector('.month-prep-toggle[aria-expanded="true"]')
    calendar.querySelectorAll('.month-prep').forEach(item => setPrepOpen(item, open))
  }
  all.textContent = calendar.querySelector('.month-prep-toggle[aria-expanded="true"]')
    ? '준비 시작 모두 접기' : '준비 시작 모두 펼치기'
  try { localStorage.setItem('workspace.closedPrepDays', JSON.stringify([...closedPrepDays])) } catch {}
}

// The selected date belongs to the shared daily/weekly/monthly state.
// Keep every dated entry in the DOM, including those already completed.
function monthlyCalendar(d) {
  const first = month(d), end = month(d, 1)
  const weekdays = [...week].map(name => '<span>' + name + '</span>').join('')
  const starts = new Map(), approvals = new Map()
  for (const task of items) {
    if (!task.a || !task.days?.length) continue
    if (task.sheetKeys) for (const step of [1,2]) {
      const when=task.days[step]
      if (!approvals.has(when)) approvals.set(when,[])
      approvals.get(when).push([task,step])
    }
    const start = task.days[0]
    if (start === task.d) continue
    if (!starts.has(start)) starts.set(start, [])
    starts.get(start).push(task)
  }
  const taskIndex = new Map(pool.map((task, i) => [task,i]))
  function event(task, prep) {
    const finished = prep ? task.p > 0 : task.done
    const groupName = esc(groups[task.g])
    const label = prep ? md(task.d)+(task.done?' 처리 완료':' 처리 예정') :
      task.d !== task.raw ? '원래 '+md(task.raw) : ''
    return `<button class="month-event c${task.g}${prep?' is-prep':''}${finished?' is-finished':''}"
        onclick="edit(${taskIndex.get(task)})">
      <span class="event-group">${finished?'✓ ':''}${groupName}</span>
      <span class="event-name">${esc(task.title)}</span>
      ${task.checkKey||task.sheetKeys?'<span class="event-meta xl-calendar">'+esc(task.checkKey?task.note:SheetPlan.summary(task))+'</span>':''}
      ${label ? '<span class="event-meta">'+label+'</span>' : ''}
    </button>`
  }
  function eventList(list,prep=false) {
    // Preserve stable ordering within each section while moving finished items below.
    const done = task => prep ? task.p > 0 : task.done
    return [...list].sort((a,b) => Number(done(a))-Number(done(b)))
      .map(task => event(task,prep)).join('')
  }
  let grid='', index='', hasPrep=false, anyOpen=false
  for(let date=add(first,-dow(first));date<end || dow(date);date=add(date,1)) {
    const outside = date<first || date>=end
    const holiday = db.off.includes(date) ? '휴무' : db.work.includes(date) ? '' : holidays[date]
    const day = +date.slice(8), name = dayName(date)
    const state = [off(date)?'is-off':'',date===today?'is-today':'',date===d?'is-chosen':''].join(' ')
    if(outside) {
      grid+='<div class="month-outside" aria-hidden="true">'+day+'</div>'
      index+='<span></span>'
      continue
    }
    const processing = due(date), prep = starts.get(date) || []
    const open = !closedPrepDays.has(date)
    if (prep.length) {
      hasPrep = true
      if (open) anyOpen = true
    }
    const action = "monthSelect('"+date+"')"
    index+=`<button class="${state}" aria-label="${name}로 이동" aria-pressed="${date===d}" onclick="${action}">${day}</button>`
    grid+=`<section id="month-day-${date}" class="month-day ${state}" aria-label="${name}">
      <div class="month-day-head">
        <button class="month-date" aria-pressed="${date===d}" aria-label="${name} 선택" onclick="${action}">
          <strong>${day}</strong><span class="month-day-name">${week[dow(date)]}요일</span>
          ${holiday?'<span class="month-holiday">'+esc(holiday)+'</span>':''}
        </button>
        <button class="month-index-jump" onclick="document.querySelector('.month-index').scrollIntoView()">날짜 찾기 ↑</button>
        <button class="month-add" aria-label="${name} 업무 추가" title="이 날짜에 업무 추가"
          onclick="addOn('${date}',group)">＋</button>
      </div>
      ${eventList(processing)}
      ${(approvals.get(date)||[]).map(([t,n])=>`<button class="month-event xl-approval c${t.g}${t.p>n?' is-finished':''}" onclick="edit(${taskIndex.get(t)})">
        <span class="event-group">${t.p>n?'✓ ':''}${esc(groups[t.g])} · ${esc(t.steps[n])}</span>
        <span class="event-name">${esc(t.title)}</span></button>`).join('')}
      ${prep.length ? `<div class="month-prep" data-date="${date}">
        <button class="month-prep-toggle" aria-expanded="${open}" aria-controls="prep-${date}"
          aria-label="${name} 준비 시작 ${prep.length}건" onclick="toggleMonthPrep(this)">
          준비 시작 <span>${prep.length}건</span>
        </button>
        <div class="month-prep-list" id="prep-${date}" ${open?'':'hidden'}>${eventList(prep,true)}</div>
      </div>` : ''}
    </section>`
  }
  return `<div class="full-month">
    <div class="month-tools">
      <strong>${+first.slice(5,7)}월 업무</strong>
      ${hasPrep?'<button class="month-prep-all" onclick="toggleMonthPrep(this)">준비 시작 모두 '+(anyOpen?'접기':'펼치기')+'</button>':''}
      <button onclick="monthSelect('${d}')">${md(d)} 선택일로 이동 ↓</button>
    </div>
    <div class="month-index" aria-label="날짜 바로가기">${weekdays}${index}</div>
    <div class="month-weekdays" aria-hidden="true">${weekdays}</div>
    <div class="month-grid">${grid}</div>
    <button class="month-back" onclick="window.scrollTo(0,0)">↑ 달력 위로</button>
  </div>`
}

function monthSelect(date) {
  go(date)
  document.getElementById('month-day-'+date)?.scrollIntoView({block:'start'})
}
