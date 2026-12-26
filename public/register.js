// The register shares task and annual records with the calendar. A payment's
// checklist covers the whole batch, independently of each linked task.
function registerView() {
  return ledger.view()
}

const ledger = (() => {
  const sections = ['지급 준비표', '연간 업무', '확인 메모', '전체 업무']
  const steps = approvalSteps
  const offsets = approvalOffsets
  const paymentKey = n => 'pay:' + month(selected) + ':' + n
  const guideKey = i => 'guide:' + i
  const annualList = (m, i) => db.annual[m] ?? (annual[i] || '').split(/ · | \/ /).filter(Boolean)
  const normalize = s => String(s ?? '').toLocaleLowerCase().replace(/\s/g, '')
  const queries = sections.map(() => '')
  let section = 0

  function view() {
    const tabs = sections.map((name, i) => btn(name, 'ledger.tab(' + i + ')', i === section ? 'on' : '')).join('')
    const actions = ['ledger.payment()', 'annualEdit(-1)', 'ledger.guide()', 'edit()']
    const labels = ['지급 항목', '이달 업무', '메모', '업무']
    return `<section class="register">
      <div class="reg-tabs">${tabs}</div>
      <div class="bar reg-tools">
        <input type="search" aria-label="${sections[section]} 검색" placeholder="${sections[section]} 검색"
          value="${esc(queries[section])}" oninput="ledger.search(this.value)">
        ${btn('＋ ' + labels[section] + ' 추가', actions[section], 'accent')}
      </div>
      <div id="reg-list">${list()}</div>
    </section>`
  }

  function list() {
    const q = normalize(queries[section])
    const find = (...values) => !q || values.some(v => normalize(v).includes(q))
    return [payments, years, guides, tasks][section](find) || '<p>해당 항목이 없습니다.</p>'
  }

  function tasks(find) {
    const m = month(selected), end = month(m, 1)
    const result = pool.filter(t => t.d >= m && t.d < end && matches(t) &&
      find(t.title, t.note, groups[t.g], t.type, md(t.d)))
      .sort((a, b) => a.d.localeCompare(b.d) || a.title.localeCompare(b.title, 'ko'))
    const done = result.filter(t => t.done).length
    return `<p>처리일 기준 · 총 ${result.length}건 중 ${done}건 완료</p>` + (result.map(t => {
      const stage = t.done ? '완료' : md(t.next) + ' ' + (t.a?t.steps[t.p]:'처리 예정')
      return btn(`<span>${dayName(t.d)}</span><span>
        <small>${color(t.g)}${esc(groups[t.g])} · ${esc(t.type)}</small>
        <strong>${esc(t.title)}</strong></span>
        <span class="${t.done ? 'accent' : t.next < today ? 'late' : ''}">${esc(stage)}</span>`,
        'edit(' + pool.indexOf(t) + ')', 'reg-task')
    }).join('') || empty)
  }

  function payments(find) {
    const m = month(selected), last = +add(month(m, 1), -1).slice(8)
    const cards = [...(db.payments || [])].sort((a, b) => a.n - b.n).map(({n, title}) => {
      if (!Number.isInteger(n) || n < 1 || n > 31) return ''
      const linked = pool.filter(t => t.raw.slice(0, 7) === m.slice(0, 7) && (
        t.type === '매월' && t.payment === n || t.sheetKeys && !t.payment && +t.raw.slice(8) === n))
      if (group >= 0 && !linked.some(matches)) return ''
      const raw = add(m, Math.min(n, last) - 1), day = before(raw)
      if (!find(title, md(day), n + '일', ...linked.map(t => t.title))) return ''
      const p = Number(db.progress[paymentKey(n)]) || 0
      const timeline = steps.map((name, i) => {
        const d = before(day, offsets[i])
        return `<button ${i > p ? 'disabled' : ''} aria-pressed="${i < p}"
          class="${i < p ? 'reg-done' : i === p ? 'reg-next' : ''}"
          onclick="ledger.step(${n},${i})">
          <small>${i < p ? '✓' : i === p ? '다음' : i + 1} · ${dayName(d)}</small>${name}
        </button>`
      }).join('')
      const links = linked.map(t => btn((t.done ? '✓ ' : '') + esc(t.title),
        'edit(' + pool.indexOf(t) + ')')).join('')
      return `<section class="reg-box">
        <div class="bar">
          <strong class="grow">${esc(title)}</strong>
          <span class="accent">${p}/${steps.length}</span>
          ${btn('수정', 'ledger.payment(' + n + ')')}
        </div>
        <small>매월 ${n === 31 ? '말일' : n + '일'} · 지급 ${dayName(day)}${raw !== day ? ' (원래 ' + md(raw) + ')' : ''}</small>
        <div class="reg-timeline">${timeline}</div>
        ${links ? '<div class="reg-links"><small>관련 업무</small>' + links + '</div>' : ''}
      </section>`
    }).join('')
    return '<p>지급일별로 모든 건을 마친 뒤 각 단계를 누르세요. 개별 업무의 완료 여부는 따로 기록합니다.</p>' + (cards || empty)
  }

  function step(n, i) {
    const key = paymentKey(n), p = db.progress[key] || 0
    if (i > p) return
    if (i + 1 < p && !confirm('이 단계와 이후 단계의 완료를 취소할까요?')) return
    db.progress[key] = i < p ? i : i + 1
    save()
  }

  function changePaymentDay(from, to) {
    for (const key of Object.keys(db.progress)) {
      if (!key.startsWith('pay:') || !key.endsWith(':' + from)) continue
      if (to) db.progress[key.slice(0, key.lastIndexOf(':') + 1) + to] = db.progress[key]
      delete db.progress[key]
    }
    for (const t of [...db.tasks, ...Object.values(db.edits), ...Object.values(db.rules)]) {
      if (t.payment !== from) continue
      if (to) t.payment = to
      else delete t.payment
    }
  }

  function payment(n) {
    const templates = db.payments || []
    const current = templates.find(x => x.n === n)
    show(current ? '지급 항목 수정' : '지급 항목 추가', `<form id="reg-form">
      <label>항목명<input required maxlength="180" id="reg-name" value="${esc(current?.title)}"></label>
      <label>매월 지급 기준일 (31 = 말일)<input id="reg-number" type="number" required min="1" max="31" value="${n || ''}"></label>
      <p>변경 사항은 모든 달의 지급 준비표에 적용됩니다. 관련 업무의 처리일은 그대로 유지됩니다.</p>
      <div class="bar">${current ? '<button type="button" id="reg-delete" class="late">삭제</button>' : ''}
        <span class="grow"></span><button class="primary">저장</button></div></form>`)
    if (current) $('reg-delete').onclick = () => {
      if (!confirm('이 항목과 모든 달의 지급 단계 기록을 지울까요? 관련 업무는 유지됩니다.')) return
      db.payments = templates.filter(t => t.n !== n)
      changePaymentDay(n, null)
      save()
    }
    $('reg-form').onsubmit = event => {
      event.preventDefault()
      const title = $('reg-name').value.trim(), day = +$('reg-number').value
      if (!title) return alert('항목명을 입력하세요.')
      if (day !== n && templates.some(t => t.n === day)) return alert('이미 등록된 기준일입니다. 같은 날 지급하는 항목은 한 항목으로 묶어 주세요.')
      if (current && day !== n) changePaymentDay(n, day)
      if (current) Object.assign(current, {title, n:day})
      else db.payments = [...templates, {title, n:day}]
      save()
    }
  }

  function checkLine(text, done, toggle, edit) {
    return `<div class="bar reg-line">
      <button class="check" aria-label="완료" aria-pressed="${done}" onclick="${toggle}">${done ? '✓' : ''}</button>
      ${btn(esc(text), edit, 'grow' + (done ? ' strike' : ''))}
    </div>`
  }

  function years(find) {
    const jan = selected.slice(0, 4) + '-01-01'
    return Array.from({length:12}, (_, i) => {
      const m = month(jan, i), all = annualList(m, i)
      const rows = all.map((title, j) => find(title, (i + 1) + '월') ?
        checkLine(title, !!db.progress[m + j], `ledger.year(${i},${j},true)`, `ledger.year(${i},${j})`) : '').join('')
      if (!rows && queries[section] && !find((i + 1) + '월')) return ''
      return `<section class="reg-year ${month(selected) === m ? 'reg-here' : ''}">
        <div class="bar"><strong>${i + 1}월</strong><span class="grow"></span>
        ${btn('＋ 추가', 'ledger.year(' + i + ',-1)', 'accent')}</div>
        ${rows || '<small>등록된 업무가 없습니다.</small>'}</section>`
    }).join('')
  }

  function year(i, j, toggle) {
    const m = month(selected.slice(0, 4) + '-01-01', i)
    if (month(selected) !== m) go(m)
    if (toggle) toggleYear(j)
    else annualEdit(j)
  }

  function guides(find) {
    const rows = (db.guides || []).map((title, i) => find(title) ?
      checkLine(title, !!db.progress[guideKey(i)], 'ledger.check(' + i + ')', 'ledger.guide(' + i + ')') : '').join('')
    return '<p>모든 달에 공통으로 쓰는 메모입니다. 내용을 누르면 수정할 수 있습니다.</p>' + (rows || empty)
  }

  function guide(i) {
    const notes = db.guides || []
    const editing = i !== undefined
    show(editing ? '확인 메모 수정' : '확인 메모 추가', `<form id="reg-form">
      <label>메모<textarea rows="5" required maxlength="2000" id="reg-note">${esc(notes[i])}</textarea></label>
      <div class="bar">${editing ? '<button type="button" class="late" id="reg-delete">삭제</button>' : ''}
        <span class="grow"></span><button class="primary">저장</button></div></form>`)
    if (editing) $('reg-delete').onclick = () => {
      if (!confirm('메모를 삭제할까요?')) return
      notes.splice(i, 1)
      for (let j = i; j < notes.length; j++) db.progress[guideKey(j)] = db.progress[guideKey(j+1)] || 0
      delete db.progress[guideKey(notes.length)]
      save()
    }
    $('reg-form').onsubmit = event => {
      event.preventDefault()
      const text = $('reg-note').value.trim()
      if (!text) return alert('내용을 입력하세요.')
      if (editing) notes[i] = text
      else db.guides = [...notes, text]
      save()
    }
  }

  function check(i) {
    const key = guideKey(i)
    db.progress[key] = +!db.progress[key]
    save()
  }

  function tab(i) {
    section = i
    render()
  }

  function search(value) {
    queries[section] = value
    $('reg-list').innerHTML = list()
  }

  return {view, tab, search, payment, step, guide, check, year}
})()
