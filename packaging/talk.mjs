import { createHmac, randomUUID } from 'node:crypto'

export const kinds = {
  spreadsheet: {
    edits: [
      {
        edit: 'setCells',
        at: 'A1',
        values: [
          ['Region', 'Revenue'],
          ['North', 120],
          ['South', 80],
          ['Total', '=SUM(B2:B3)'],
        ],
      },
    ],
    shows: '200',
    instead: [{ edit: 'setCells', at: 'B2', values: [[170]] }],
    then: '250',
    part: 'xl/workbook.xml',
  },
  deck: {
    edits: [{ edit: 'addSlide', layout: 'Title and Content', where: 'end', title: 'Outlook', texts: ['Margins held'] }],
    shows: 'Margins held',
    instead: [{ edit: 'replaceText', find: 'Margins', replacement: 'Profits' }],
    then: 'Profits held',
    part: 'ppt/presentation.xml',
  },
  document: {
    edits: [{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Margins held' }] }],
    shows: 'Margins held',
    instead: [{ edit: 'replaceText', find: 'Margins', replacement: 'Profits' }],
    then: 'Profits held',
    part: 'word/document.xml',
  },
}
export const holds = (reply, text) => JSON.stringify([reply.cells, reply.text]).includes(text)

export function signedBy(secret, server, { id, name, organisation, agent }) {
  const iat = Math.floor(Date.now() / 1000),
    part = (its) => Buffer.from(JSON.stringify(its)).toString('base64url')
  const { origin: aud } = new URL(server),
    { id: within } = organisation
  const text = `${part({ alg: 'HS256', typ: 'JWT' })}.${part({ sub: id, name, organizations: [organisation], ...(agent === undefined ? {} : { agent: { ...agent, organization: within, scopes: ['read', 'write'] } }), aud, iat, exp: iat + 3000 })}`
  return `${text}.${createHmac('sha256', secret).update(text).digest('base64url')}`
}
export async function patiently(ask) {
  for (let i = 0; i < 8; i++) {
    const reply = await ask()
    if (reply.refused !== 'again') return reply
    process.stdout.write(`      the server says: ${reply.message}\n`)
    await new Promise((go) => setTimeout(go, 15_000))
  }
  return ask()
}

export function talkTo(server) {
  async function call(path, { body, key, cookie, method = body === undefined ? 'GET' : 'POST' } = {}) {
    const answer = await fetch(new URL(path, server), {
        method,
        redirect: 'manual',
        headers: {
          accept: 'application/json, text/event-stream',
          ...(body === undefined ? {} : { 'content-type': 'application/json' }),
          ...(method === 'GET' ? {} : { origin: server }),
          ...(key === undefined ? {} : { authorization: `Bearer ${key}` }),
          ...(cookie === undefined ? {} : { cookie }),
        },
        ...(body === undefined ? {} : { body: JSON.stringify(body) }),
      }),
      bytes = Buffer.from(await answer.arrayBuffer()),
      isJson = answer.headers.get('content-type')?.includes('json') === true
    return {
      status: answer.status,
      bytes,
      said: isJson ? JSON.parse(bytes.toString('utf8')) : undefined,
      cookie: answer.headers
        .getSetCookie()
        .map((c) => c.split(';')[0])
        .join('; '),
    }
  }
  async function good(path, wishes) {
    const answer = await call(path, wishes)
    if (answer.status !== 200)
      throw new Error(`${path} said ${answer.status}: ${answer.bytes.toString('utf8').slice(0, 300)}`)
    return answer
  }
  function agent(key) {
    const turns = { last: 0 },
      changeId = () => `g1-${randomUUID()}`
    const tool = async (method, params) => {
      const { said } = await good('/mcp', { key: key, body: { jsonrpc: '2.0', id: ++turns.last, method, params } })
      if (said.error !== undefined) throw new Error(said.error.message)
      return said.result
    }
    const overMcp = (name, input) =>
      patiently(async () => {
        const { isError, structuredContent } = await tool('tools/call', { name, arguments: input })
        return isError ? structuredContent.error : structuredContent
      })
    const overHttp = (name, input) =>
      patiently(async () => {
        const { status, said } = await call(`/v1/${name}`, { key, body: input })
        return status === 200 ? said : { refused: status, ...said?.error }
      })
    return { key, tool, overMcp, overHttp, changeId }
  }
  async function changes(ask, its, id, edits) {
    const before = await ask('fetch', { id, what: 'content' })
    return ask('edit', {
      id,
      changeId: its.changeId(),
      request: before.request,
      seen: [before.seen],
      baseRevision: before.revision,
      edits,
    })
  }
  async function file(its, id, format) {
    let { url } = await its.overHttp('download', { id, format })
    return url === undefined ? Buffer.alloc(0) : (await good(url)).bytes
  }
  return { call, good, agent, changes, file }
}
