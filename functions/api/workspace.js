import {validState} from '../../public/validate.js'

const cookie = '__Host-workspace'
const headers = {'Cache-Control':'private, no-store', 'X-Content-Type-Options':'nosniff'}
const reply = (status, body = {}, extra = {}) =>
  Response.json(body, {status,headers:{...headers,...extra}})
const issue = (key,seconds) => ({
  'Set-Cookie':cookie+'='+key+'; HttpOnly; Secure; SameSite=Strict; Path=/; Max-Age='+seconds
})

export async function onRequest({request,env}) {
  const method = request.method
  const origin = request.headers.get('Origin')
  if (request.headers.get('X-Workspace') !== '1' ||
    (origin && origin !== new URL(request.url).origin)) return reply(403)
  if (method === 'DELETE') return reply(200,{},issue('',0))
  if (!['POST','GET','PUT'].includes(method)) return reply(405)
  const key = method === 'POST' ? request.headers.get('X-Device-Key') :
    request.headers.get('Cookie')?.split(';').map(s=>s.trim()).find(s=>s.startsWith(cookie+'='))?.slice(cookie.length+1)
  if (!key || !/^[0-9a-f]{64}$/.test(key)) return reply(401)
  const hash = Array.from(new Uint8Array(await crypto.subtle.digest('SHA-256',new TextEncoder().encode(key))),
    x => x.toString(16).padStart(2,'0')).join('')
  try {
    const row = await env.DB.prepare('SELECT version FROM workspace WHERE id=1 AND token_hash=?').bind(hash).first()
    if (!row) return reply(401)
    if (method === 'POST') return reply(200,{},issue(key,31536000))
    if (method === 'GET') {
      if (String(row.version) === request.headers.get('X-Version')) return reply(200,{version:row.version})
      const state = await env.DB.prepare('SELECT version, payload FROM workspace WHERE id=1 AND token_hash=?').bind(hash).first()
      return reply(200,{version:state.version,data:JSON.parse(state.payload)})
    }
    if (!request.headers.get('Content-Type')?.startsWith('application/json')) return reply(415)
    if (+request.headers.get('Content-Length') > 1500000) return reply(413)
    const body = await request.arrayBuffer()
    if (body.byteLength > 1500000) return reply(413)
    let input
    try { input=JSON.parse(new TextDecoder().decode(body)) } catch {return reply(400)}
    if (!input || !Number.isSafeInteger(input.version) || !validState(input.data)) return reply(422)
    const change = await env.DB.prepare(
      'UPDATE workspace SET payload=?, version=version+1 WHERE id=1 AND token_hash=? AND version=?'
    ).bind(JSON.stringify(input.data),hash,input.version).run()
    return change.meta.changes === 1 ? reply(200,{version:input.version+1}) : reply(409)
  } catch {return reply(503)}
}
