import {validState} from './validate.js'
import {upgrade} from './upgrade.js'

const endpoint = '/api/workspace'
const main = document.querySelector('main')
const lock = $('gate')
const status = $('syncStatus')
const bar = $('notice')
let version = 0, base, dirty = false, saving = false, reading = false, conflict = false
let timer
const clone = o => JSON.parse(JSON.stringify(o))
const equal = (a,b) => JSON.stringify(a) === JSON.stringify(b)

function indicate(text, state='') {
  status.textContent = text
  status.dataset.state = state
}

async function request(method, headers={}, body) {
  const controller = new AbortController()
  const timeout = setTimeout(()=>controller.abort(), 16000)
  try {
    const res = await fetch(endpoint, {
      method, headers:{'X-Workspace':'1',...headers}, body,
      credentials:'same-origin', cache:'no-store', redirect:'error', signal:controller.signal
    })
    if (!res.ok) throw Object.assign(new Error('workspace'), {code:res.status})
    return await res.json()
  } finally { clearTimeout(timeout) }
}

function gate(message) {
  main.hidden = true
  document.body.classList.remove('ready')
  $('modal').close()
  lock.hidden = false
  $('gateText').textContent = message
  indicate('연결 대기')
}

function display(data) {
  if (!validState(data.data)) throw new Error('invalid state')
  version = data.version
  base = upgrade(data.data)
  db = clone(base)
  render()
  main.hidden = false
  lock.hidden = true
  document.body.classList.add('ready')
  if(!display.started){
    display.started=true
    ManualSync.start({ready:manualVersion,exchange:exchangeChecks})
    ExcelLinks.start()
  }
  ManualSync.notify()
  indicate('일정 동기화 완료','ok')
  bar.hidden = true
}

function notice(message, choices) {
  bar.textContent = message+' '
  for (const [label,action] of choices) {
    const button=document.createElement('button')
    button.textContent=label
    button.onclick=action
    bar.append(button)
  }
  bar.hidden=false
}

// Compare each changed record against the last common version. Never
// discard a competing edit to the same record without user confirmation.
function combine(old, local, remote) {
  const choose=(a,b,c)=>{
    if(equal(b,c)||equal(a,c))return b
    if(equal(a,b))return c
    throw new Error('conflict')
  }
  function merge(a,b,c) {
    const result = {}
    for (const k of new Set([...Object.keys(a),...Object.keys(b),...Object.keys(c)])) {
      const v=choose(a[k],b[k],c[k])
      if(v!==undefined) result[k]=v
    }
    return result
  }
  const byId=list=>Object.fromEntries(list.map(t=>[t.id,t]))
  const next={}
  for (const k of new Set([...Object.keys(old),...Object.keys(local),...Object.keys(remote)])) {
    if(k==='tasks') next.tasks=Object.values(merge(byId(old.tasks),byId(local.tasks),byId(remote.tasks)))
    else if(['progress','annual','rules','edits','completedOn','excel','xplan','xmatch'].includes(k)) next[k]=merge(old[k]||{},local[k]||{},remote[k]||{})
    else next[k]=choose(old[k],local[k],remote[k])
  }
  if(!validState(next))throw new Error('invalid')
  return next
}

async function reconcile() {
  const latest=await request('GET')
  latest.data=upgrade(latest.data)
  if($('modal').open) { setTimeout(flush,1000);return }
  try {
    const merged=combine(base,db,latest.data)
    version=latest.version
    base=latest.data
    db=clone(merged)
    dirty=!equal(base,db)
    render()
  } catch {
    conflict=true
    indicate('동시 수정 확인','error')
    notice('다른 기기에서 같은 항목을 바꿨습니다. 현재 수정본을 백업한 뒤 최신 자료를 불러와 다시 반영하세요.',[
      ['수정본 백업',backup],
      ['최신 자료 열기',()=>{if(confirm('이 기기의 미저장 변경을 버리고 서버 자료를 열까요?')){dirty=false;location.reload()}}]
    ])
  }
}
async function flush(){
  if(!dirty||saving||conflict||!version)return
  saving=true
  clearTimeout(timer)
  indicate('저장 중')
  try {
    while(dirty&&!conflict) {
      const sent=clone(db)
      try{
        const saved=await request('PUT',{'Content-Type':'application/json'},JSON.stringify({version,data:sent}))
        base=sent
        version=saved.version
        dirty=!equal(db,sent)
      } catch(e) {
        if(e.code!==409)throw e
        await reconcile()
        if($('modal').open)return
      }
    }
    if(!dirty){
      bar.hidden=true
      indicate('일정 동기화 완료','ok')
      ManualSync.notify()
    }
  } catch(e) {
    indicate('미저장','error')
    const error = e.code===413?'저장 용량을 초과했습니다.':e.code===422?'저장할 내용의 형식을 확인하세요.':
      '연결이 끊겼습니다. 창을 닫지 마세요. 자동으로 다시 저장합니다.'
    notice(error,[['다시 저장',flush],['수정본 백업',backup]])
    if(![413,422].includes(e.code))timer=setTimeout(flush,10000)
  } finally {saving=false}
}

window.save = function() {
  if(!version)return
  dirty=true
  $('modal').close()
  render()
  flush()
}

// The private workbook watcher can only update existing progress keys.
// Use the same validation, version check, queue and conflict handling as the UI.
function manualVersion(){
  if(dirty||saving||reading||conflict||!version||$('modal').open||$('writer').open||
     document.hidden||window.excelBusy||!document.body.classList.contains('ready'))return 0
  return version
}
async function exchangeChecks(expected,updates){
  if(!expected||expected!==manualVersion())return 0
  const remote=await request('GET',{'X-Version':String(expected)})
  if(expected!==manualVersion())return 0
  if(remote.version!==expected){display(remote);return 0}
  if(!updates.length)return expected
  const next=clone(db)
  for(const {key,p,annual} of updates){
    if(!key||!Number.isInteger(p)||p<0||p>4)throw Error('완료 단계를 확인하세요.')
    next.progress[key]=p
    if(annual)continue
    // A checkbox conveys completion, not the dates of past approvals.
    const old=next.completedOn[key]||[]
    next.completedOn[key]=Array.from({length:p},(_,i)=>old[i]??null)
  }
  if(!validState(next))throw Error('완료 정보를 저장할 수 없습니다.')
  db=next
  dirty=true
  render()
  await flush()
  return manualVersion()===expected+1?version:0
}

async function refresh(){
  if(saving||reading||dirty||$('modal').open||$('writer').open||document.hidden||window.excelBusy)return
  if(rollCalendarDay()&&version)render()
  reading=true
  const v=version
  try{
    const result=await request('GET',{'X-Version':String(v)})
    if(saving||dirty||$('modal').open||$('writer').open||window.excelBusy||v!==version)return
    if(result.version!==v)display(result)
    else {indicate('일정 동기화 완료','ok');bar.hidden=true}
  } catch(e){
    if(saving||dirty)return
    if(!version)gate('자료를 불러오지 못했습니다. 인터넷 연결을 확인한 후 다시 시도하세요.')
    else indicate('연결 확인 필요','error')
  } finally { reading=false }
}

window.validBackup = validState
window.upgradeBackup = upgrade
window.localBackup = function() {
  const old=localStorage.getItem('haru1')
  if(!old||!JSON.parse(old).tasks?.length)return alert('이전 브라우저 기록이 없습니다.')
  downloadData(JSON.parse(old),'이전-브라우저')
}

// Remove obsolete fragments from legacy bookmarks.
if(location.hash.startsWith('#key='))history.replaceState(null,'',location.pathname)
window.addEventListener('beforeunload',e=>{if(dirty){e.preventDefault();e.returnValue=true}})
window.addEventListener('online',()=>dirty?flush():refresh())
document.addEventListener('visibilitychange',()=>{if(!document.hidden)refresh()})
window.addEventListener('focus',refresh)
window.addEventListener('pageshow',e=>{if(e.persisted)refresh()})
setInterval(()=>{if(version)refresh()},15000)
refresh()
