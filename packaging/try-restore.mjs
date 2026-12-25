import { execFile } from 'node:child_process'
import { randomBytes, randomUUID } from 'node:crypto'
import { cp, mkdir, mkdtemp, readdir, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import { version } from './image-tag.mjs'
import { holds, kinds, patiently, signedBy, talkTo } from './talk.mjs'
import { tried } from './tried.mjs'

const [archive] = process.argv.slice(2)
if (archive === undefined) {
  process.stderr.write(
    `Give the archive that bundle.mjs made:\n  bun --no-env-file --no-install packaging/try-restore.mjs packaging/dist/office-${version}-arm64.tar.gz\n`,
  )
  process.exit(2)
}
const folder = await mkdtemp(join(tmpdir(), 'office-try-restore-')),
  { check, done } = tried(),
  secret = randomBytes(24).toString('hex'),
  places = []
const wait = (ms) => new Promise((go) => setTimeout(go, ms))
const run = (cwd, command, ...args) =>
  new Promise((go) => {
    execFile(command, args, { cwd, maxBuffer: 1e8 }, (error, stdout, stderr) => {
      go({ code: error === null ? 0 : error.code, text: `${stdout}${stderr}`, stdout })
    })
  })
async function must(cwd, command, ...args) {
  const its = await run(cwd, command, ...args)
  if (its.code !== 0) throw new Error(`${command} ${args.join(' ')} did not succeed:\n${its.text.slice(-2000)}`)
  return its
}

async function computer(name) {
  const at = join(folder, name),
    port = 20_000 + Math.floor(Math.random() * 20_000),
    address = `http://localhost:${port}`,
    record = join(at, 'other-disk/office-record')
  await mkdir(at)
  await must(at, 'tar', '-xzf', resolve(archive), '--strip-components', '1')
  await mkdir(record, { recursive: true })
  await writeFile(
    join(at, '.env'),
    `COMPOSE_PROJECT_NAME=office-try-${name}-${randomBytes(3).toString('hex')}\nOFFICE_PORT=${port}\nOFFICE_RECORD=${record}\nHOST_APP_URL=http://localhost:1/\nHOST_APP_SECRET=${secret}\n`,
  )
  places.push(at)
  return { at, record, address, ...talkTo(address) }
}
const starts = async ({ at }) => /Open http/.test((await must(at, './start.sh')).text)
const token = ({ address }, name, agent) =>
  signedBy(secret, address, {
    id: name.toLowerCase(),
    name,
    organisation: { id: 'company', name: 'Company', role: name === 'Boss' ? 'admin' : 'member' },
    agent,
  })
const comes = async (its, name) => {
  const key = token(its, name)
  await its.good('/v1/me', { key })
  return {
    do: (action, input) =>
      patiently(async () => {
        const { status, said } = await its.call(`/v1/${action}`, { key, body: input })
        return status === 200 ? said : { refused: status, ...said?.error }
      }),
  }
}
const ben = 'member:company:ben'
const changeId = (generation = 'g1') => `${generation}-${randomUUID()}`
async function goesThrough(who, action, input) {
  const asked = await who.do(action, { ...input, changeId: changeId() })
  if (asked.approvalUrl === undefined) return asked
  const id = asked.approvalUrl.split('/').at(-1)
  return who.do('decide', { id, decisions: [{ item: id, choice: 'approve' }], changeId: changeId() })
}
const isOpenTo = async (who, id) =>
  (await who.do('fetch', { id, what: 'content' })).refused === undefined
const filesOf = async (at) => (await readdir(at, { recursive: true })).sort().join()

try {
  const old = await computer('old'),
    started = await starts(old)
  check('the first server starts with a record on another disk', started)
  const boss = await comes(old, 'Boss'),
    its = old.agent(token(old, 'Boss', { id: 'try', name: 'Try' }))
  await comes(old, 'Ben')
  const made = []
  for (const [type, { edits, shows }] of Object.entries(kinds)) {
    const { id } = await its.overHttp('create', { type, title: `A ${type}`, changeId: its.changeId() })
    const first = await old.changes(its.overHttp, its, id, edits)
    check(`the old server makes a ${type}`, first.status === 'done', first)
    made.push({ id, shows, type })
  }
  const removed = (await its.overHttp('create', { type: 'document', title: 'Away for good', changeId: its.changeId() }))
      .id,
    [kept] = made
  for (const id of [kept.id, removed])
    await goesThrough(boss, 'share', { id, change: { kind: 'give', to: ben, role: 'viewer' } })
  check(
    'Ben can open what was shared with him',
    (await isOpenTo(await comes(old, 'Ben'), kept.id)) && (await isOpenTo(await comes(old, 'Ben'), removed)),
  )

  const backed = await must(old.at, './backup.sh', 'first')
  check(
    'backup.sh makes a backup while the server runs',
    /The backup of .* is in backups\/first/.test(backed.text) &&
      (await readdir(join(old.at, 'backups/first'))).includes('backup.json'),
    backed.text,
  )

  await goesThrough(boss, 'share', { id: kept.id, change: { kind: 'remove', from: ben } })
  await goesThrough(boss, 'delete', { id: removed })
  await must(
    old.at,
    'docker',
    'compose',
    'exec',
    '--no-TTY',
    'database',
    'psql',
    '--username',
    'office_owner',
    '--dbname',
    'office',
    '--command',
    "update artifact set gone_at = gone_at - interval '31 days' where gone_at is not null",
  )
  await must(old.at, 'docker', 'compose', 'restart', 'server')
  const left = async () =>
    (
      await must(
        old.at,
        'docker',
        'compose',
        'exec',
        '--no-TTY',
        'database',
        'psql',
        '--username',
        'office_owner',
        '--dbname',
        'office',
        '--tuples-only',
        '--no-align',
        '--command',
        `select count(*) from artifact where id = '${removed}'`,
      )
    ).stdout.trim()
  for (let i = 0; i < 90 && (await left()) !== '0'; i++) await wait(2_000)
  check('a file is deleted for good 30 days after it was put into the bin', (await left()) === '0')
  check('Ben cannot open it any more', !(await isOpenTo(await comes(old, 'Ben'), kept.id)))

  const fresh = await computer('new')
  await cp(join(old.at, 'backups/first'), join(fresh.at, 'backups/first'), { recursive: true })
  const without = await run(fresh.at, './restore.sh', 'backups/first')
  check(
    'a restore without the record stops, says what it cannot know, and names the way to say yes',
    without.code !== 0 &&
      /There is no record of what was taken away/.test(without.text) &&
      /--open-without-knowing/.test(without.text),
    without.text.slice(-600),
  )
  await cp(old.record, fresh.record, { recursive: true })
  const noEnd = await run(fresh.at, './restore.sh', 'backups/first')
  check(
    'with the record of a server that is gone it asks if the record is complete',
    noEnd.code !== 0 && /--open-without-knowing/.test(noEnd.text),
    noEnd.text.slice(-600),
  )
  const restored = await must(fresh.at, './restore.sh', 'backups/first', '--open-without-knowing')
  process.stdout.write(
    `\n${restored.text
      .split('\n')
      .filter((line) => /^(We went|Access|Look|The server is|What was|Everything)|record/.test(line))
      .join('\n')}\n\n`,
  )
  await starts(fresh)
  const again = await comes(fresh, 'Boss')
  for (const { id, shows, type } of made) {
    const there = await again.do('fetch', { id, what: 'content' })
    check(`the new server has the ${type}`, holds(there, shows), there)
  }
  check(
    'on the new server Ben cannot open it, and the file that was deleted for good is gone',
    !(await isOpenTo(await comes(fresh, 'Ben'), kept.id)) && !(await isOpenTo(again, removed)),
  )
  const now = await again.do('fetch', { id: kept.id, what: 'content' }),
    edited = await again.do('edit', {
      id: kept.id,
      changeId: changeId('g2'),
      request: now.request,
      seen: [now.seen],
      baseRevision: now.revision,
      edits: kinds.spreadsheet.instead,
    })
  check('people go on working on the new server', edited.status === 'done', edited)

  const over = await run(old.at, './restore.sh', 'backups/first')
  check(
    'a restore over the running server knows everything and needs no yes',
    over.code === 0 && /Everything that was taken away since the backup is known/.test(over.text),
    over.text.slice(-800),
  )
  await starts(old)
  check(
    'Ben cannot open it there either, and the file stays away',
    !(await isOpenTo(await comes(old, 'Ben'), kept.id)) && !(await isOpenTo(await comes(old, 'Boss'), removed)),
  )
  const asItWas = await run(old.at, './restore.sh', 'backups/first', '--as-it-was')
  await starts(old)
  check(
    '--as-it-was gives the access and the file back',
    asItWas.code === 0 && (await isOpenTo(await comes(old, 'Ben'), removed)),
    asItWas.text.slice(-800),
  )
  const forgotten = await run(old.at, './restore.sh', '--forget-before')
  check(
    '--forget-before deletes what was kept beside',
    forgotten.code === 0 && /Deleted 2 databases and 2 folders/.test(forgotten.text),
    forgotten.text.slice(-600),
  )
  await starts(old)
  const bad = join(old.at, 'backups/first/files'),
    before = await filesOf(join(old.at, 'backups')),
    [first] = (await readdir(bad, { recursive: true, withFileTypes: true })).filter((f) => f.isFile())
  await writeFile(join(first.parentPath, first.name), 'not what it was')
  const damaged = await run(old.at, './restore.sh', 'backups/first')
  check(
    'a damaged backup is refused, and the server runs again by itself',
    damaged.code !== 0 &&
      (await filesOf(join(old.at, 'backups'))) === before &&
      (await must(old.at, 'docker', 'compose', 'ps', '--status', 'running', '--quiet', 'server')).stdout.trim() !== '',
    damaged.text.slice(-600),
  )
} catch (error) {
  check(error instanceof Error ? error.message : String(error), false)
} finally {
  for (const at of places)
    await run(at, 'docker', 'compose', '--profile', 'tools', 'down', '--volumes', '--timeout', '5')
  await rm(folder, { recursive: true, force: true, maxRetries: 5, retryDelay: 500 }).catch(() => {
    process.stdout.write(`Delete ${folder} yourself\n`)
  })
}
done()
