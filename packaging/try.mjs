import { randomBytes } from 'node:crypto'
import { parseArgs } from 'node:util'
import { holds, kinds, talkTo } from './talk.mjs'
import { tried } from './tried.mjs'

const {
  positionals: [given],
  values: { 'without-pictures': noPictures },
} = parseArgs({ allowPositionals: true, options: { 'without-pictures': { type: 'boolean', default: false } } })
if (given === undefined || !URL.canParse(given)) {
  process.stderr.write(
    'Give the address of a running server, or the first link that it printed:\n  bun --no-env-file --no-install packaging/try.mjs "http://localhost:4100/#key=first_..."\nOn a server that has accounts already, set TRY_EMAIL and TRY_PASSWORD to one of them\n',
  )
  process.exit(2)
}
const at = new URL(given),
  server = at.origin,
  firstKey = /^#key=(.+)$/.exec(at.hash)?.[1],
  run = randomBytes(3).toString('hex')
const email = process.env.TRY_EMAIL ?? `try-${run}@example.com`,
  password = process.env.TRY_PASSWORD ?? randomBytes(18).toString('base64url')
const { check, refuses, done } = tried()

const { call, good, agent, changes, file } = talkTo(server)
async function organisation(arrival, name) {
  return (await good('/sign-in/found', { body: { arrival, name } })).cookie
}
const agentKey = async (cookie, name) => (await good('/v1/keys', { cookie, body: { name, onlyReads: false } })).said.key

async function tryKind(its, type) {
  const { edits, shows, instead, then, part } = kinds[type] ?? {}
  if (edits === undefined) {
    check(`${type}: there is something to try`, false)
    return undefined
  }
  const title = `Try ${run} ${type}`,
    made = await its.overHttp('create', { type, title, changeId: its.changeId() }),
    { id } = made,
    read = () => its.overHttp('fetch', { id, what: 'content' })
  check(`${type}: make one over HTTP`, made.status === 'done', made)
  if (made.status !== 'done') return undefined
  const first = await changes(its.overMcp, its, id, edits)
  check(`${type}: change it over MCP`, first.status === 'done', first)
  check(`${type}: the change is there`, holds(await read(), shows))
  const second = await changes(its.overHttp, its, id, instead)
  check(`${type}: change it over HTTP`, second.status === 'done' && holds(await read(), then), second)
  const undone = await its.overMcp('undo', { of: [second.change], changeId: its.changeId() }),
    after = await read()
  check(
    `${type}: undo takes the last change back, and no other`,
    undone.status === 'done' && holds(after, shows) && !holds(after, then),
    undone,
  )
  const office = await file(its, id, 'office'),
    pdf = await file(its, id, 'pdf')
  check(
    `${type}: download the Office file`,
    office.subarray(0, 2).toString() === 'PK' && office.includes(part),
    office.length,
  )
  check(`${type}: download a PDF`, pdf.subarray(0, 5).toString() === '%PDF-' && pdf.includes('%%EOF'), pdf.length)
  const picture = await its.overHttp('fetch', { id, what: 'picture' })
  if (noPictures)
    check(`${type}: the server says that it cannot draw a picture`, picture.refused === 'unsupported', picture.refused)
  else
    check(
      `${type}: see a picture of it`,
      Buffer.from(picture.picture ?? '', 'base64')
        .subarray(1, 4)
        .toString() === 'PNG',
      picture,
    )
  const found = await its.overHttp('search', { query: title })
  check(`${type}: find it`, found.results?.some((r) => r.id === id) === true, found.refused)
  return { id, title, change: first.change }
}
async function tryPdf(its, deck) {
  const bytes = await file(its, deck, 'pdf'),
    sent = await its.overHttp('upload', { name: 'Try.pdf', size: bytes.length, changeId: its.changeId() })
  const put = await fetch(sent.url, {
    method: 'PUT',
    headers: { 'content-type': 'application/octet-stream' },
    body: bytes,
  })
  const made = await its.overHttp('create', {
      type: 'pdf',
      title: `Try ${run} pdf`,
      from: sent.uploadId,
      changeId: its.changeId(),
    }),
    { id } = made
  check('pdf: upload an ordinary PDF', put.ok && made.status === 'done', made)
  if (made.status !== 'done') return
  const look = async () => {
    const reply = await its.overMcp('fetch', { id, what: 'object', place: 'pdf.content 1' }),
      lines = (reply.objects ?? []).filter((one) => one.kind === 'line')
    return { reply, lines, text: lines.map((one) => one.pdf.line.text).join(' ') }
  }
  const seen = async () => (await its.overHttp('fetch', { id, what: 'picture', place: 'page 1' })).picture ?? ''
  const before = await look(),
    picture = await seen(),
    [line] = before.lines
  check(
    'pdf: read its lines and see the page',
    line !== undefined && Buffer.from(picture, 'base64').subarray(1, 4).toString() === 'PNG',
    before.reply,
  )
  if (line === undefined) return
  const { request, seen: shown, revision } = before.reply,
    edits = [{ edit: 'editPageText', revision, page: 1, lines: [{ id: line.id, text: 'Rewritten here' }] }]
  const change = await its.overMcp('edit', {
      id,
      changeId: its.changeId(),
      request,
      seen: [shown],
      baseRevision: revision,
      edits,
    }),
    after = await look()
  check(
    'pdf: rewrite a line of it',
    change.status === 'done' && after.text.includes('Rewritten here') && (await seen()) !== picture,
    change,
  )
  const saved = await file(its, id, 'pdf')
  check(
    'pdf: download the changed PDF',
    saved.subarray(0, 5).toString() === '%PDF-' && !saved.equals(bytes),
    saved.length,
  )
  const undone = await its.overHttp('undo', { of: [change.change], changeId: its.changeId() })
  check(
    'pdf: undo brings the page back',
    undone.status === 'done' && (await look()).text === before.text && (await seen()) === picture,
    undone,
  )
}
async function listens(id, key) {
  const ticket = (await call('/v1/ticket', { key, body: {} })).said?.ticket,
    socket = new WebSocket(`${server.replace(/^http/, 'ws')}/live`),
    timer = AbortSignal.timeout(5_000)
  return new Promise((resolve) => {
    timer.addEventListener('abort', () => {
      resolve('nothing')
      socket.close()
    })
    socket.addEventListener('close', () => {
      resolve('closed')
    })
    socket.addEventListener('open', () => {
      socket.send(JSON.stringify({ kind: 'hello', id, ticket }))
    })
    socket.addEventListener('message', ({ data }) => {
      const { kind } = JSON.parse(data)
      resolve(kind)
      socket.close()
    })
  })
}
async function tryToReach(name, stranger, theirs, own) {
  const { id, title, change } = theirs,
    { request, seen, revision } = await stranger.overHttp('fetch', { id: own })
  await refuses(`${name}: read it`, () => stranger.overHttp('fetch', { id }))
  await refuses(`${name}: read it over MCP`, () => stranger.overMcp('fetch', { id }))
  await refuses(`${name}: change it`, () =>
    stranger.overHttp('edit', {
      id,
      changeId: stranger.changeId(),
      baseRevision: revision,
      request,
      seen: [seen],
      edits: [{ edit: 'rename', title: 'mine' }],
    }),
  )
  await refuses(`${name}: copy it`, () =>
    stranger.overHttp('create', { type: 'spreadsheet', title: 'mine', from: id, changeId: stranger.changeId() }),
  )
  await refuses(`${name}: download it`, () => stranger.overHttp('download', { id, format: 'office' }))
  await refuses(`${name}: undo a change in it`, () =>
    stranger.overHttp('undo', { of: [change], changeId: stranger.changeId() }),
  )
  await refuses(`${name}: delete it`, () => stranger.overHttp('delete', { id, changeId: stranger.changeId() }))
  await refuses(`${name}: share it`, () =>
    stranger.overHttp('share', {
      id,
      change: { kind: 'give', to: 'everyone', role: 'viewer' },
      changeId: stranger.changeId(),
    }),
  )
  const snapshot = await call(`/v1/files/${id}/snapshot`, { key: stranger.key }),
    found = await stranger.overHttp('search', { query: title }),
    live = await listens(id, stranger.key)
  check(`${name}: get what the app opens`, snapshot.status === 404, snapshot.status)
  check(`${name}: find it`, found.results?.length === 0, found)
  check(`${name}: follow it live`, live === 'closed', live)
}

const health = await call('/health')
check('the server is well', health.status === 200 && health.said?.status === 'done', health.status)
const arrived =
  firstKey === undefined
    ? await good('/sign-in', { body: { email, password } })
    : await good('/sign-in/new', { body: { key: firstKey, email, name: 'Try', password } })
const first = agent(await agentKey(await organisation(arrived.said.arrival, `First ${run}`), 'Try one'))
check(
  `${firstKey === undefined ? 'sign in' : 'make the first account'}, an organisation and an agent key`,
  first.key.length > 20,
)
if (firstKey !== undefined) {
  const again = await call('/sign-in/new', {
    body: { key: firstKey, email: `again-${email}`, name: 'Again', password },
  })
  check('the first link works once', again.status !== 200, again.status)
}
const { tools } = await first.tool('tools/list', {}),
  { said: description } = await good('/v1/description')
check(
  'MCP lists its tools',
  ['search', 'fetch', 'create', 'edit', 'undo'].every((name) => tools.some((t) => t.name === name)),
  tools.length,
)

const offered = Object.keys(description.edits ?? {}).filter((name) => !['folder', 'file', 'pdf'].includes(name)),
  made = []
check(
  'the server describes folder and shared file edits',
  ['folder', 'file'].every((type) => Object.hasOwn(description.edits ?? {}, type)),
)
for (const type of offered) {
  const one = await tryKind(first, type)
  if (one !== undefined) made.push(one)
}
const deckHere = made[offered.indexOf('deck')]
if (description.edits?.pdf !== undefined && deckHere !== undefined) await tryPdf(first, deckHere.id)
check(
  'the server offers all three editors',
  Object.keys(kinds).every((type) => offered.includes(type)),
)

const office = await good('/sign-in', { body: { email, password } }),
  secondBoss = await organisation(office.said.arrival, `Second ${run}`),
  stranger = `stranger-${run}@example.com`
const { said: invited } = await good('/v1/invites', {
    cookie: secondBoss,
    body: { email: stranger, administrator: true },
  }),
  invite = new URLSearchParams(new URL(invited.url).hash.slice(1)).get('invite')
const guest = await good('/sign-in/new', { body: { key: invite, email: stranger, name: 'Stranger', password } }),
  [theirs] = guest.said.organisations
const entered = await good('/sign-in/organisation', { body: { arrival: guest.said.arrival, organisation: theirs.id } }),
  other = agent(await agentKey(entered.cookie, 'Try two'))
check('somebody else joins a second organisation through an invitation', guest.said.organisations.length === 1)
const own = await other.overHttp('create', {
  type: offered[0],
  title: 'Separate workspace',
  changeId: other.changeId(),
})
check('the second organisation can make its own files', own.status === 'done', own)
for (const [i, one] of made.entries())
  await tryToReach(`the second organisation cannot, ${offered[i]}`, other, one, own.id)
check(
  'the first organisation still hears its own file live',
  made.length > 0 && (await listens(made[0].id, first.key)) === 'welcome',
)
const noKey = await call('/v1/search', { body: {} }),
  wrongKey = await call('/v1/search', { key: 'ok_wrong', body: {} })
check('without a key nothing opens', noKey.status === 401 && wrongKey.status === 401, [noKey.status, wrongKey.status])
done()
