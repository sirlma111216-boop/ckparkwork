// The selected date belongs to the shared daily/weekly/monthly state.
// Keep every dated entry in the DOM, including those already completed.
function monthlyCalendar(d) {
  const first = month(d), end = month(d, 1)
  const weekdays = [...week].map(name => '<span>' + name + '</span>').join('')
  const starts = new Map()
  for (const task of items) {
    if (!task.a || !task.days?.length) continue
    const start = task.days[0]
    if (start === task.d) continue
    if (!starts.has(start)) starts.set(start, [])
    starts.get(start).push(task)
  }
  const taskIndex = new Map(pool.map((task, i) => [task,i]))
  function event(task, prep) {
    const finished = prep ? task.p > 0 : task.done
    const groupName = esc(groups[task.g])
    const label = prep ? '준비 시작 · '+md(task.d)+' 처리' :
      task.d !== task.raw ? '원래 '+md(task.raw) : ''
    return `<button class="month-event c${task.g}${prep?' is-prep':''}${finished?' is-finished':''}"
        onclick="edit(${taskIndex.get(task)})">
      <span class="event-group">${finished?'✓ ':''}${groupName}</span>
      <span class="event-name">${esc(task.title)}</span>
      ${label ? '<span class="event-meta">'+label+'</span>' : ''}
    </button>`
  }
  function eventList(list,prep=false) {
    // Preserve stable ordering within each section while moving finished items below.
    const done = task => prep ? task.p > 0 : task.done
    return [...list].sort((a,b) => Number(done(a))-Number(done(b)))
      .map(task => event(task,prep)).join('')
  }
  let grid='', index=''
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
      ${prep.length?'<div class="month-prep-title">준비 시작</div>'+eventList(prep,true):''}
    </section>`
  }
  return `<div class="full-month">
    <div class="month-tools">
      <strong>${+first.slice(5,7)}월 업무</strong>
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
