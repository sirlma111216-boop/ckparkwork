import {validState} from '../../public/validate.js'

const headers = {'Cache-Control':'private, no-store', 'X-Content-Type-Options':'nosniff'}
const reply = (status, body = {}, extra = {}) =>
  Response.json(body, {status,headers:{...headers,...extra}})
export async function onRequest({request,env}) {
  const method = request.method
  const origin = request.headers.get('Origin')
  if (request.headers.get('X-Workspace') !== '1' ||
    (origin && origin !== new URL(request.url).origin)) return reply(403)
  if (!['GET','PUT'].includes(method)) return reply(405)
  if (new URL(request.url).hostname !== 'ckparkwork.pages.dev') return reply(403)
  try {
    const row = await env.DB.prepare('SELECT version FROM workspace WHERE id=1').first()
    if (!row) return reply(503)
    if (method === 'GET') {
      if (String(row.version) === request.headers.get('X-Version')) return reply(200,{version:row.version})
      const state = await env.DB.prepare('SELECT version, payload FROM workspace WHERE id=1').first()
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
      'UPDATE workspace SET payload=?, version=version+1 WHERE id=1 AND version=?'
    ).bind(JSON.stringify(input.data),input.version).run()
    return change.meta.changes === 1 ? reply(200,{version:input.version+1}) : reply(409)
  } catch {return reply(503)}
}
