import { execFile, spawn } from 'node:child_process'
import { randomBytes } from 'node:crypto'
import { existsSync } from 'node:fs'
import { mkdtemp, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { promisify } from 'node:util'
import { holds, kinds, signedBy, talkTo } from './talk.mjs'
import { tried } from './tried.mjs'

const run = promisify(execFile),
  root = fileURLToPath(new URL('..', import.meta.url)),
  [ref = 'HEAD'] = process.argv.slice(2),
  folder = await mkdtemp(join(tmpdir(), 'office-back-')),
  { check, done } = tried(),
  ours = { container: undefined, server: undefined }
const wait = (ms) => new Promise((go) => setTimeout(go, ms)),
  port = 20_000 + Math.floor(Math.random() * 20_000),
  address = `http://localhost:${port}`,
  password = randomBytes(12).toString('hex'),
  secret = randomBytes(24).toString('hex')
const { good, agent, changes, file } = talkTo(address)
const before = {
    name: `the version before (${(await run('git', ['-C', root, 'rev-parse', '--short', ref])).stdout.trim()})`,
    at: join(folder, 'before'),
  },
  next = { name: 'the next version', at: root, program: process.execPath }

async function unpack() {
  await run('sh', ['-c', 'mkdir "$2" && git -C "$0" archive "$1" | tar -x -C "$2"', root, ref, before.at])
  before.program = existsSync(join(before.at, 'bun.lock')) ? 'bun' : process.execPath
  await run(before.program === 'bun' ? 'bun' : 'pnpm', ['install', '--frozen-lockfile'], {
    cwd: before.at,
    maxBuffer: 1e8,
  })
}
async function database() {
  ours.container = (
    await run('docker', [
      'run',
      '--detach',
      '--tmpfs',
      '/var/lib/postgresql/data',
      '--env',
      'POSTGRES_USER=office_owner',
      '--env',
      'POSTGRES_DB=office',
      '--env',
      `POSTGRES_PASSWORD=${password}`,
      '--publish',
      '127.0.0.1::5432',
      'postgres:16',
    ])
  ).stdout.trim()
  for (let i = 0; i < 120; i++) {
    if (
      await run('docker', [
        'exec',
        ours.container,
        'pg_isready',
        '--host',
        '127.0.0.1',
        '--username',
        'office_owner',
      ]).then(
        () => true,
        () => false,
      )
    )
      break
    await wait(500)
  }
  return `postgres://office_owner@127.0.0.1:${(await run('docker', ['port', ours.container, '5432'])).stdout.trim().split(':').at(-1)}/office`
}
async function starts({ name, at, program }, owner) {
  const env = {
    PATH: process.env.PATH,
    HOME: process.env.HOME,
    OFFICE_ADDRESS: address,
    OFFICE_PORT: String(port),
    OFFICE_HOST: 'localhost',
    OFFICE_FILES: join(folder, 'files'),
    OFFICE_DATABASE: owner,
    OFFICE_DATABASE_PASSWORD: password,
    HOST_APP_URL: 'http://localhost:1/',
    HOST_APP_SECRET: secret,
  }
  const server = spawn(program, [join(at, 'app/src/server/serve.ts')], {
      env,
      stdio: ['ignore', 'pipe', 'pipe'],
    }),
    its = { server, text: '' }
  for (const out of [server.stdout, server.stderr])
    out.setEncoding('utf8').on('data', (part) => {
      its.text += part
    })
  ours.server = server
  for (let i = 0; i < 480 && server.exitCode === null; i++) {
    if (/Open http/.test(its.text)) {
      check(`${name} starts`, true)
      return /http\S+#key=(\S+)/.exec(its.text)?.[1]
    }
    await wait(250)
  }
  throw new Error(`${name} did not start:\n${its.text}`)
}
const hadAccounts = async () =>
  !(await run('git', ['-C', root, 'ls-tree', '--name-only', ref, 'packages/server/migrations/'])).stdout.includes(
    '049-agent-access.sql',
  )
async function beginsAnew(owner) {
  const key = await starts(before, owner),
    boss = { email: 'boss@example.test', password: 'a long password for trying' }
  const {
    said: { arrival },
  } = await good('/sign-in/new', { body: { key, name: 'Boss', ...boss } })
  await good('/sign-in/found', { body: { arrival, name: 'Company' } })
  await stops()
  const said = await starts(next, owner).then(
    () => '',
    (error) => error.message,
  )
  check(
    `${next.name} leaves a database with accounts alone and says why`,
    /begin with an empty database/.test(said),
    said,
  )
  await stops()
  await starts(before, owner)
}
async function stops() {
  const { server } = ours
  if (server === undefined || server.exitCode !== null) return
  const ended = new Promise((go) => server.once('close', go))
  server.kill('SIGTERM')
  await Promise.race([ended, wait(20_000).then(() => server.kill('SIGKILL'))])
}
const seen = async (its, { id }) => {
  const { cells, text, revision } = await its.overHttp('fetch', { id, what: 'content' })
  return { revision, content: JSON.stringify([cells, text]) }
}
async function makes(its, version) {
  const made = []
  for (const [type, { edits, shows, instead, then }] of Object.entries(kinds)) {
    const { id } = await its.overHttp('create', {
        type,
        title: `${type} of ${version.name}`,
        changeId: its.changeId(),
      }),
      first = await changes(its.overHttp, its, id, edits),
      links = type === 'document'
    if (links) {
      const linked = await changes(its.overHttp, its, id, [
        { edit: 'linkTo', at: 'paragraph 1', part: { from: 0, to: 0 }, artifact: made[0].id, address: 'Sheet1!B4' },
      ])
      check(
        `${version.name} shows the total of a spreadsheet in a document`,
        linked.status === 'done' && holds(await its.overHttp('fetch', { id, what: 'content' }), '250'),
        linked,
      )
    }
    const second = await changes(its.overHttp, its, id, instead)
    check(`${version.name} makes and edits a ${type}`, first.status === 'done' && second.status === 'done', [
      first,
      second,
    ])
    made.push({ id, type, shows, instead, then, links, change: second.change })
  }
  return made
}
async function goesOn(its, version, files) {
  for (const one of files) {
    const { id, type, shows, then, instead } = one,
      undone = await its.overHttp('undo', { of: [one.change], changeId: its.changeId() })
    check(
      `${version.name} takes back what was done last in the ${type}`,
      undone.status === 'done' && holds(await its.overHttp('fetch', { id, what: 'content' }), shows),
      undone,
    )
    if (one.links) {
      const updated = await changes(its.overHttp, its, id, [{ edit: 'updateLinks', links: 'all' }])
      check(
        `${version.name} brings the number in the document up to date`,
        updated.status === 'done' || /already|up to date|nothing/i.test(updated.message ?? ''),
        updated,
      )
    }
    const again = await changes(its.overHttp, its, id, instead),
      now = await its.overHttp('fetch', { id, what: 'content' })
    check(`${version.name} edits the ${type}`, again.status === 'done' && holds(now, then), again)
    one.change = again.change
    const office = await file(its, id, 'office')
    check(
      `${version.name} gives out the ${type} as an Office file`,
      office.subarray(0, 2).toString() === 'PK',
      office.length,
    )
    one.last = await seen(its, one)
  }
}
async function readsAll(its, version, files) {
  for (const one of files) {
    const now = await seen(its, one)
    check(
      `${version.name} reads the ${one.type} exactly as the other version left it`,
      now.content === one.last.content && now.revision === one.last.revision,
      [one.last, now],
    )
    const old = []
    for (let revision = 1; revision <= one.last.revision; revision++) {
      const reply = await its.overHttp('fetch', { id: one.id, what: 'content', revision })
      if (reply.refused !== undefined) old.push([revision, reply.refused, reply.message])
    }
    check(`${version.name} shows each of the ${one.last.revision} states before`, old.length === 0, old)
  }
}
async function goesBack(owner) {
  await starts(before, owner)
  const its = agent(
      signedBy(secret, address, {
        id: 'boss',
        name: 'Boss',
        organisation: { id: 'company', name: 'Company', role: 'admin' },
        agent: { id: 'drill', name: 'Drill' },
      }),
    ),
    files = await makes(its, before)
  for (const one of files) one.last = await seen(its, one)
  for (const version of [next, before, next]) {
    await stops()
    await starts(version, owner)
    await readsAll(its, version, files)
    await goesOn(its, version, files)
    const more = await makes(its, version)
    for (const one of more) one.last = await seen(its, one)
    files.push(...more)
  }
}

try {
  await unpack()
  const owner = await database()
  if (await hadAccounts()) await beginsAnew(owner)
  else await goesBack(owner)
} catch (error) {
  check(error instanceof Error ? error.message : String(error), false)
} finally {
  await stops()
  if (ours.container !== undefined) await run('docker', ['rm', '--force', '--volumes', ours.container])
  await rm(folder, { recursive: true, force: true, maxRetries: 5, retryDelay: 500 })
}
done()
