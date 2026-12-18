import { randomBytes, randomUUID } from 'node:crypto'
import { parseArgs } from 'node:util'
import { tried } from './tried.mjs'

const kinds = {
  spreadsheet: {
    edits: [{ edit: 'setCells', at: 'A1', values: [['Region', 'Revenue'], ['North', 120], ['South', 80], ['Total', '=SUM(B2:B3)']] }], shows: '200', instead: [{ edit: 'setCells', at: 'B2', values: [[170]] }], then: '250', part: 'xl/workbook.xml',
  },
  deck: { edits: [{ edit: 'addSlide', layout: 'Title and Content', position: 'end', title: 'Outlook', texts: ['Margins held'] }], shows: 'Margins held', instead: [{ edit: 'replaceText', find: 'Margins', replacement: 'Profits' }], then: 'Profits held', part: 'ppt/presentation.xml' },
  document: { edits: [{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Margins held' }] }], shows: 'Margins held', instead: [{ edit: 'replaceText', find: 'Margins', replacement: 'Profits' }], then: 'Profits held', part: 'word/document.xml' },
}
const { positionals: [given], values: { 'without-pictures': noPictures } } = parseArgs({ allowPositionals: true, options: { 'without-pictures': { type: 'boolean', default: false } } })
if (given === undefined || !URL.canParse(given)) {
  process.stderr.write('Give the address of a running server, or the first link that it printed:\n  node packaging/try.mjs "http://localhost:4100/#key=first_..."\nOn a server that has accounts already, set TRY_EMAIL and TRY_PASSWORD to one of them\n')
  process.exit(2)
}
const at = new URL(given), server = at.origin, firstKey = /^#key=(.+)$/.exec(at.hash)?.[1], run = randomBytes(3).toString('hex')
const email = process.env.TRY_EMAIL ?? `try-${run}@example.com`, password = process.env.TRY_PASSWORD ?? randomBytes(18).toString('base64url')
const { check, refuses, done } = tried()

async function call(path, { body, key, cookie, method = body === undefined ? 'GET' : 'POST' } = {}) {
  const answer = await fetch(new URL(path, server), {
    method, redirect: 'manual', headers: { accept: 'application/json, text/event-stream', ...(body === undefined ? {} : { 'content-type': 'application/json', origin: server }), ...(key === undefined ? {} : { authorization: `Bearer ${key}` }), ...(cookie === undefined ? {} : { cookie }) },
    ...(body === undefined ? {} : { body: JSON.stringify(body) }),
  }), bytes = Buffer.from(await answer.arrayBuffer()), isJson = answer.headers.get('content-type')?.includes('json') === true
  return { status: answer.status, bytes, said: isJson ? JSON.parse(bytes.toString('utf8')) : undefined, cookie: answer.headers.getSetCookie().map((c) => c.split(';')[0]).join('; ') }
}
async function good(path, wishes) {
  const answer = await call(path, wishes)
  if (answer.status !== 200) throw new Error(`${path} said ${answer.status}: ${answer.bytes.toString('utf8').slice(0, 300)}`)
  return answer
}
async function organisation(arrival, name) { return (await good('/sign-in/found', { body: { arrival, name } })).cookie }
const agentKey = async (cookie, name) => (await good('/v1/keys', { cookie, body: { name, onlyReads: false } })).said.key

function agent(key) {
  const turns = { last: 0 }, changeId = () => `g1-${randomUUID()}`
  const tool = async (method, params) => {
    const { said } = await good('/mcp', { key: key, body: { jsonrpc: '2.0', id: ++turns.last, method, params } })
    if (said.error !== undefined) throw new Error(said.error.message)
    return said.result
  }
  const overMcp = async (name, input) => { const { isError, structuredContent } = await tool('tools/call', { name, arguments: input }); return isError ? structuredContent.error : structuredContent }
  const overHttp = async (name, input) => { const { status, said } = await call(`/v1/${name}`, { key, body: input }); return status === 200 ? said : { refused: status, ...said?.error } }
  return { key, tool, overMcp, overHttp, changeId }
}
async function changes(ask, its, id, edits) {
  const before = await ask('fetch', { id, what: 'content' })
  return ask('edit', { id, changeId: its.changeId(), request: before.request, seen: [before.seen], baseRevision: before.revision, edits })
}
async function file(its, id, format) {
  let { url } = await its.overHttp('download', { id, format })
  return url === undefined ? Buffer.alloc(0) : (await good(url)).bytes
}
const holds = (reply, text) => JSON.stringify([reply.cells, reply.text]).includes(text)

async function tryKind(its, type) {
  const { edits, shows, instead, then, part } = kinds[type] ?? {}
  if (edits === undefined) { check(`${type}: there is something to try`, false); return undefined }
  const title = `Try ${run} ${type}`, made = await its.overHttp('create', { type, title, changeId: its.changeId() }), { id } = made, read = () => its.overHttp('fetch', { id, what: 'content' })
  check(`${type}: make one over HTTP`, made.status === 'done', made)
  if (made.status !== 'done') return undefined
  const first = await changes(its.overMcp, its, id, edits)
  check(`${type}: change it over MCP`, first.status === 'done', first)
  check(`${type}: the change is there`, holds(await read(), shows))
  const second = await changes(its.overHttp, its, id, instead)
  check(`${type}: change it over HTTP`, second.status === 'done' && holds(await read(), then), second)
  const undone = await its.overMcp('undo', { of: [second.change], changeId: its.changeId() }), after = await read()
  check(`${type}: undo takes the last change back, and no other`, undone.status === 'done' && holds(after, shows) && !holds(after, then), undone)
  const office = await file(its, id, 'office'), pdf = await file(its, id, 'pdf')
  check(`${type}: download the Office file`, office.subarray(0, 2).toString() === 'PK' && office.includes(part), office.length)
  check(`${type}: download a PDF`, pdf.subarray(0, 5).toString() === '%PDF-' && pdf.includes('%%EOF'), pdf.length)
  const picture = await its.overHttp('fetch', { id, what: 'picture' })
  if (noPictures) check(`${type}: the server says that it cannot draw a picture`, picture.refused === 'unsupported', picture.refused)
  else check(`${type}: see a picture of it`, Buffer.from(picture.picture ?? '', 'base64').subarray(1, 4).toString() === 'PNG', picture)
  const found = await its.overHttp('search', { query: title })
  check(`${type}: find it`, found.results?.some((r) => r.id === id) === true, found.refused)
  return { id, title, change: first.change }
}
async function listens(id, key) {
  const ticket = (await call('/v1/ticket', { key, body: {} })).said?.ticket, socket = new WebSocket(`${server.replace(/^http/, 'ws')}/live`), timer = AbortSignal.timeout(5_000)
  return new Promise((resolve) => {
    timer.addEventListener('abort', () => { resolve('nothing'); socket.close() })
    socket.addEventListener('close', () => { resolve('closed') })
    socket.addEventListener('open', () => { socket.send(JSON.stringify({ kind: 'hello', artifact: id, ticket })) })
    socket.addEventListener('message', ({ data }) => { const { kind } = JSON.parse(data); resolve(kind); socket.close() })
  })
}
async function tryToReach(name, stranger, theirs, own) {
  const { id, title, change } = theirs, { request, seen, revision } = await stranger.overHttp('fetch', { id: own })
  await refuses(`${name}: read it`, () => stranger.overHttp('fetch', { id }))
  await refuses(`${name}: read it over MCP`, () => stranger.overMcp('fetch', { id }))
  await refuses(`${name}: change it`, () => stranger.overHttp('edit', { id, changeId: stranger.changeId(), baseRevision: revision, request, seen: [seen], edits: [{ edit: 'rename', title: 'mine' }] }))
  await refuses(`${name}: copy it`, () => stranger.overHttp('create', { type: 'spreadsheet', title: 'mine', from: id, changeId: stranger.changeId() }))
  await refuses(`${name}: download it`, () => stranger.overHttp('download', { id, format: 'office' }))
  await refuses(`${name}: undo a change in it`, () => stranger.overHttp('undo', { of: [change], changeId: stranger.changeId() }))
  await refuses(`${name}: delete it`, () => stranger.overHttp('delete', { id, changeId: stranger.changeId() }))
  await refuses(`${name}: share it`, () => stranger.overHttp('share', { id, change: { kind: 'give', to: 'everyone', role: 'viewer' }, changeId: stranger.changeId() }))
  const snapshot = await call(`/v1/files/${id}/snapshot`, { key: stranger.key }), found = await stranger.overHttp('search', { query: title }), live = await listens(id, stranger.key)
  check(`${name}: get what the app opens`, snapshot.status === 404, snapshot.status)
  check(`${name}: find it`, found.results?.length === 0, found)
  check(`${name}: follow it live`, live === 'closed', live)
}

const health = await call('/health')
check('the server is well', health.status === 200 && health.said?.status === 'done', health.status)
const arrived = firstKey === undefined ? await good('/sign-in', { body: { email, password } }) : await good('/sign-in/new', { body: { key: firstKey, email, name: 'Try', password } })
const first = agent(await agentKey(await organisation(arrived.said.arrival, `First ${run}`), 'Try one'))
check(`${firstKey === undefined ? 'sign in' : 'make the first account'}, an organisation and an agent key`, first.key.length > 20)
if (firstKey !== undefined) { const again = await call('/sign-in/new', { body: { key: firstKey, email: `again-${email}`, name: 'Again', password } }); check('the first link works once', again.status !== 200, again.status) }
const { tools } = await first.tool('tools/list', {}), { said: description } = await good('/v1/description')
check('MCP lists its tools', ['search', 'fetch', 'create', 'edit', 'undo'].every((name) => tools.some((t) => t.name === name)), tools.length)

const offered = Object.keys(description.edits ?? {}), made = []
for (const type of offered) { const one = await tryKind(first, type); if (one !== undefined) made.push(one) }
check('the server offers at least one kind of file', offered.length > 0)

const office = await good('/sign-in', { body: { email, password } }), secondBoss = await organisation(office.said.arrival, `Second ${run}`), stranger = `stranger-${run}@example.com`
const { said: invited } = await good('/v1/invites', { cookie: secondBoss, body: { email: stranger, administrator: true } }), invite = new URLSearchParams(new URL(invited.url).hash.slice(1)).get('invite')
const guest = await good('/sign-in/new', { body: { key: invite, email: stranger, name: 'Stranger', password } }), [theirs] = guest.said.organisations
const entered = await good('/sign-in/organisation', { body: { arrival: guest.said.arrival, organisation: theirs.id } }), other = agent(await agentKey(entered.cookie, 'Try two'))
check('somebody else joins a second organisation through an invitation', guest.said.organisations.length === 1)
const own = await other.overHttp('create', { type: offered[0], title: `Own ${run}`, changeId: other.changeId() })
check('the second organisation can make its own files', own.status === 'done', own)
for (const [i, one] of made.entries()) await tryToReach(`the second organisation cannot, ${offered[i]}`, other, one, own.id)
check('the first organisation still hears its own file live', made.length > 0 && await listens(made[0].id, first.key) === 'welcome')
const noKey = await call('/v1/search', { body: {} }), wrongKey = await call('/v1/search', { key: 'ok_wrong', body: {} })
check('without a key nothing opens', noKey.status === 401 && wrongKey.status === 401, [noKey.status, wrongKey.status])
done()
