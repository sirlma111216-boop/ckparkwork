// The mini calendar and task cards use the same date and occurrence keys as the planner.
function dayPicker(d) {
  const first = month(d), next = month(d, 1)
  const marks = new Set()
  for (const t of items) {
    const actual = db.completedOn?.[t.key]
    for (let i = 0; i < t.p; i++) {
      marks.add(t.days[i])
      if (actual?.[i]) marks.add(actual[i])
    }
  }
  let days = ''
  for (let x = add(first, -dow(first)); x < next || dow(x); x = add(x, 1)) {
    const holiday = holidayName(x)
    const label = x + ' ' + week[dow(x)] + '요일' + (holiday ? ' ' + holiday : '') +
      (marks.has(x) ? ' 완료 기록 있음' : '')
    const classes = [x < first || x >= next ? 'outside' : '', off(x) ? 'off' : '',
      x === today ? 'current-date' : '', marks.has(x) ? 'recorded' : ''].join(' ')
    days += `<button class="${classes}" title="${esc(label)}" aria-label="${esc(label)}"
      aria-pressed="${x === d}" data-date="${x}" onclick="go('${x}')">${+x.slice(8)}</button>`
  }
  return `<section class="day-picker" aria-label="날짜 바로 선택">
    <div class="picker-month">
      <button aria-label="이전 달" onclick="go('${month(d,-1)}')">‹</button>
      <strong>${d.slice(0,4)}년 ${+d.slice(5,7)}월</strong>
      <button aria-label="다음 달" onclick="go('${next}')">›</button>
    </div>
    <div class="picker-grid">${[...week].map(w=>'<span>'+w+'</span>').join('')}${days}</div>
    <div class="picker-key"><span>완료 기록</span>
      <button onclick="document.getElementById('day-finished').scrollIntoView({block:'start'})">완료 내역 보기 ↓</button>
    </div>
  </section>`
}

function routineLine(t) {
  if (t.a) return row(t)
  const i = pool.indexOf(t)
  return `<div class="routine-line">
    <button class="check" aria-label="${esc(t.title)} 완료" onclick="advance(${i})"></button>
    <button class="routine-title" onclick="edit(${i})">
      ${t.g ? '<small>'+color(t.g)+esc(groups[t.g])+'</small>' : ''}${esc(t.title)}
      ${t.note ? '<small>'+esc(t.note)+'</small>' : ''}
    </button>
  </div>`
}

function dailyView(d, filteredHTML) {
  const done = completed(d)
  const finished = new Set(done.map(t => t.key))
  const progress = []
  for (const t of items) {
    if (!t.a || finished.has(t.key)) continue
    for (let i = 0; i < Math.min(t.p, t.steps.length - 1); i++) {
      if (t.days[i] !== d && db.completedOn?.[t.key]?.[i] !== d) continue
      progress.push(`<button class="stage-record" onclick="edit(${pool.indexOf(t)})">
        <small>${color(t.g)}${esc(groups[t.g])} · ${esc(t.title)}</small>
        <s>${esc(t.steps[i])}</s> ✓
      </button>`)
    }
  }
  const totalRecords = done.length + progress.length
  const history = `<section id="day-finished" class="day-card">
    <h3>${dayName(d)} 완료 내역 <em>${totalRecords}</em></h3>
    ${done.map(row).join('')}${progress.join('')}
    ${totalRecords ? '' : '<p>이날 완료한 업무나 결재 단계가 없습니다.</p>'}
  </section>`
  const calendar = '<div class="day-tools">'+dayPicker(d)+overview(d)+'</div>'
  if (filteredHTML !== undefined && filteredHTML !== null) {
    const back = btn('전체 일정으로 돌아가기','go(selected)','accent')
    return `<div id="day-desk">${calendar}
      <section class="day-card day-priority">${back}${mode === 3 ? history : filteredHTML}</section>
      <div class="day-feed">${mode === 3 ? '' : history}</div></div>`
  }

  const daily = due(d).filter(t => t.type === '매일')
  const routines = daily.filter(t => !t.done)
  const scheduled = [...new Set([...due(d), ...queue(d), ...active(d)])]
    .filter(t => !t.done && !(t.type === '매일' && t.d === d))
  function siteTaskList(g) {
    const tasks = scheduled.filter(t => t.g === g || (group === g && t.also === g))
    const now = tasks.filter(t => t.d <= d)
    const prep = tasks.filter(t => t.d > d && t.next <= d)
    const later = tasks.filter(t => t.d > d && t.next > d)
    const html = now.map(row).join('') +
      (prep.length ? '<section class="prep-panel"><h4>준비 · 결재</h4>' + prep.map(row).join('') + '</section>' : '') +
      (later.length ? '<details><summary>다음 단계 예정 '+later.length+'건</summary>'+later.map(row).join('')+'</details>' : '')
    return {count: tasks.length, html}
  }
  const shared = siteTaskList(0)
  const priority = `<section class="day-priority day-card">
    ${typeof StartGuide==='undefined'?'':StartGuide.view()}
    <div class="day-title"><h3>먼저 처리할 일</h3>
      <span>일일 루틴 ${daily.length - routines.length} / ${daily.length} 완료</span>
    </div>
    ${routines.length ? routines.map(routineLine).join('') : '<p>'+(daily.length ? '일일 루틴을 모두 마쳤습니다.' : '이날 예정된 일일 루틴이 없습니다.')+'</p>'}
    ${ExcelDesk.reminders(d)}
    ${ManualSync.hint()}
    ${ExcelLinks.dayPanel()}
  </section>`
  const common = shared.count
    ? '<details class="day-card shared-tasks" open><summary>먼저 처리할 일 · '+esc(groups[0])+' '+shared.count+'건</summary>'+shared.html+'</details>'
    : ''
  const zones = [2,1,3].filter(g => group < 0 || group === g).map(g => {
    const list = siteTaskList(g)
    return `<section class="site-zone c${g}" data-group="${g}">
      <div class="day-title"><h3>${color(g)}${esc(groups[g])} <em>${list.count}</em></h3>
        <button onclick="newFor(${g})" aria-label="${esc(groups[g])} 업무 추가">＋ 추가</button>
      </div>
      ${list.html || '<p>예정된 업무가 없습니다.</p>'}
    </section>`
  }).join('')
  return `<div id="day-desk">${calendar}${priority}<div class="day-feed">${zones}${common}${history}</div></div>`
}
