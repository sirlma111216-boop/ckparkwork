import {validState} from './validate.js'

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
  base = data.data
  db = clone(base)
  render()
  main.hidden = false
  lock.hidden = true
  document.body.classList.add('ready')
  indicate('동기화 완료','ok')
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
    else if(['progress','annual','rules','edits'].includes(k)) next[k]=merge(old[k],local[k],remote[k])
    else next[k]=choose(old[k],local[k],remote[k])
  }
  if(!validState(next))throw new Error('invalid')
  return next
}

async function reconcile() {
  const latest=await request('GET')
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
      indicate('동기화 완료','ok')
    }
  } catch(e) {
    indicate('미저장','error')
    const error = e.code===413?'저장 용량을 초과했습니다.':e.code===422?'저장할 내용의 형식을 확인하세요.':
      e.code===401?'전용 링크를 새 탭에서 다시 열어 주세요.':'연결이 끊겼습니다. 창을 닫지 마세요. 자동으로 다시 저장합니다.'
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

async function refresh(){
  if(saving||reading||dirty||$('modal').open||document.hidden)return
  reading=true
  const v=version
  try{
    const result=await request('GET',{'X-Version':String(v)})
    if(saving||dirty||$('modal').open||v!==version)return
    if(result.version!==v)display(result)
    else {indicate('동기화 완료','ok');bar.hidden=true}
  } catch(e){
    if(saving||dirty)return
    if(e.code===401){
      gate('이 기기에서 처음 사용할 때는 개인 전용 링크나 QR 코드로 열어 주세요.')
      version=0
    } else if(!version)gate('자료를 불러오지 못했습니다. 인터넷 연결을 확인한 후 다시 시도하세요.')
    else indicate('연결 확인 필요','error')
  } finally { reading=false }
}

window.disconnect = async function() {
  if(dirty||saving)return alert('저장 완료 후 다시 시도하세요.')
  if(!confirm('이 기기의 연결을 해제할까요? 다시 사용할 때 전용 링크가 필요합니다.'))return
  try{await request('DELETE');location.replace('/')}catch{alert('연결 해제에 실패했습니다. 인터넷 연결을 확인하세요.')}
}
window.validBackup = validState
window.localBackup = function() {
  const old=localStorage.getItem('haru1')
  if(!old||!JSON.parse(old).tasks?.length)return alert('이전 브라우저 기록이 없습니다.')
  downloadData(JSON.parse(old),'이전-브라우저')
}

async function boot() {
  const key=new URLSearchParams(location.hash.slice(1)).get('key')
  if(key) {
    try {
      await request('POST',{'X-Device-Key':key})
      history.replaceState(null,'',location.pathname)
    } catch(e) {
      if(e.code===401)history.replaceState(null,'',location.pathname)
      gate(e.code===401?'유효한 전용 링크가 필요합니다.':'연결할 수 없습니다. 잠시 후 다시 시도하세요.')
      return
    }
  }
  await refresh()
}
// Pasting the device link into a tab on the same URL only changes its fragment.
window.addEventListener('hashchange',()=>{
  if(location.hash.startsWith('#key=')&&!dirty)location.reload()
})
window.addEventListener('beforeunload',e=>{if(dirty){e.preventDefault();e.returnValue=true}})
window.addEventListener('online',()=>dirty?flush():refresh())
document.addEventListener('visibilitychange',()=>{if(!document.hidden)refresh()})
window.addEventListener('focus',refresh)
window.addEventListener('pageshow',e=>{if(e.persisted)refresh()})
setInterval(()=>{if(version)refresh()},15000)
boot()
