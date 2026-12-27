import { execFile } from 'node:child_process'
import { randomBytes } from 'node:crypto'
import { appendFile, copyFile, mkdir, mkdtemp, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import { signedBy, talkTo } from './talk.mjs'
import { tried } from './tried.mjs'

const [archive, engine, ...more] = process.argv.slice(2)
if (archive === undefined || engine === undefined) {
  process.stderr.write(
    'Give the archive that bundle.mjs made and the engine, and other compose files if this computer needs them:\n  bun --no-env-file --no-install packaging/try-rust.mjs packaging/dist/office-0.1.6-x64.tar.gz sheet_engine.wasm\n',
  )
  process.exit(2)
}
const at = await mkdtemp(join(tmpdir(), 'office-try-rust-')),
  { check, done } = tried(),
  secret = randomBytes(24).toString('hex'),
  port = 20_000 + Math.floor(Math.random() * 20_000),
  address = `http://localhost:${port}`,
  project = `office-try-rust-${randomBytes(3).toString('hex')}`,
  rows = 3000
const run = (command, args, env = {}) =>
  new Promise((go) => {
    execFile(command, args, { cwd: at, maxBuffer: 1e8, env: { ...process.env, ...env } }, (error, stdout, stderr) => {
      go({ isGood: error === null, text: `${stdout}${stderr}` })
    })
  })
const must = async (command, ...args) => {
  const its = await run(command, args)
  if (!its.isGood) throw new Error(`${command} ${args.join(' ')} did not succeed:\n${its.text.slice(-3000)}`)
  return its.text
}
const settings = (files, ...lines) =>
  writeFile(
    join(at, '.env'),
    [
      `COMPOSE_PROJECT_NAME=${project}`,
      `COMPOSE_FILE=${[...files, ...more.map((path) => resolve(path))].join(':')}`,
      `OFFICE_PORT=${port}`,
      `OFFICE_RECORD=${join(at, 'record')}`,
      'HOST_APP_URL=http://localhost:1/',
      `HOST_APP_SECRET=${secret}`,
      ...lines,
      '',
    ].join('\n'),
  )
const { agent, changes, file } = talkTo(address)
const values = Array.from({ length: rows }, (_, i) => {
  const row = i + 1,
    before = row === 1 ? '100' : `B${row - 1}`
  return [
    row / 7,
    `=${before}*(1+$H$1)+A${row}`,
    `=SUM($A$1:A${row})/ROW()`,
    `=IF(MOD(ROW(),3)=0,B${row}-C${row},ROUND(B${row},2))`,
    `=IFERROR(INDEX($D$1:$D$${rows},MATCH(A${row},$A$1:$A$${rows},0)),"none")`,
  ]
})
async function work() {
  const its = agent(
      signedBy(secret, address, {
        id: 'rust',
        name: 'Rust',
        organisation: { id: 'company', name: 'Company', role: 'admin' },
        agent: { id: 'try', name: 'Try' },
      }),
    ),
    ask = async (action, input) => {
      const reply = await its.overHttp(action, input)
      if (reply.refused !== undefined) throw new Error(`${action} was refused: ${JSON.stringify(reply).slice(0, 600)}`)
      return reply
    },
    began = performance.now()
  const shown = async (id) => {
    const reply = await ask('fetch', { id, what: 'content', place: `Sheet1!A${rows - 20}:E${rows}` })
    return { cells: JSON.stringify(reply.cells), reply }
  }
  const { id } = await ask('create', { type: 'spreadsheet', title: 'Large', changeId: its.changeId() }),
    written = await changes(ask, its, id, [
      { edit: 'setCells', at: 'H1', values: [[0.001]] },
      { edit: 'setCells', at: 'A1', values },
    ])
  const first = await shown(id),
    moved = await changes(ask, its, id, [{ edit: 'setCells', at: 'H1', values: [[0.002]] }]),
    second = await shown(id),
    bytes = await file(its, id, 'office')
  const place = await ask('upload', { name: 'Large.xlsx', size: bytes.length, changeId: its.changeId() }),
    sent = await fetch(place.url, { method: 'PUT', body: bytes }),
    opened = await ask('create', {
      type: 'spreadsheet',
      title: 'Opened',
      from: place.uploadId,
      changeId: its.changeId(),
    }),
    third = await shown(opened.id)
  check('writes a large workbook', written.status === 'done' && first.cells?.includes('"') === true, written)
  check('changes an input', moved.status === 'done', moved)
  check('opens the file it saved', sent.ok && opened.id !== undefined, opened)
  check('shows new numbers after the change', first.cells !== second.cells, first.reply)
  check('the opened file has the same numbers', third.cells === second.cells, third.reply)
  return { numbers: [first.cells, second.cells, third.cells], ms: Math.round(performance.now() - began) }
}

try {
  await must('tar', '-xzf', resolve(archive), '--strip-components', '1')
  await mkdir(join(at, 'record'))
  await settings(['compose.yaml'])
  await must('./start.sh')
  const usual = await work()
  await mkdir(join(at, 'engine'))
  await copyFile(resolve(engine), join(at, 'engine/sheet_engine.wasm'))
  await copyFile(
    fileURLToPath(new URL('./container/compose.rust.yaml', import.meta.url)),
    join(at, 'compose.rust.yaml'),
  )
  await settings(['compose.yaml', 'compose.rust.yaml'], 'OFFICE_RUST_ENGINE=/engine/sheet_engine.wasm')
  await must('./start.sh')
  for (const service of ['server', 'first', 'second']) {
    const inside = (script) => run('docker', ['compose', 'exec', '--no-TTY', service, 'sh', '-c', script])
    check(`${service} is told to use the engine`, (await inside('test -r "$OFFICE_RUST_ENGINE"')).isGood)
    check(`${service} cannot write beside it`, !(await inside('touch /engine/other')).isGood)
  }
  const rust = await work()
  for (const [i, what] of ['after writing', 'after a change', 'in the opened file'].entries())
    check(`both engines give the same numbers ${what}`, usual.numbers[i] === rust.numbers[i])
  const whole = await run(
    process.execPath,
    ['--no-env-file', '--no-install', fileURLToPath(new URL('./try.mjs', import.meta.url)), address],
    { HOST_APP_SECRET: secret },
  )
  check(`every kind of file works: ${/\d+ good, \d+ bad/.exec(whole.text)?.[0]}`, whole.isGood, whole.text)
  const logs = await must('docker', 'compose', 'logs', 'server', 'first', 'second')
  check('the engine never stopped', !logs.includes('calculation engine stopped'))
  process.stdout.write(`      The usual engine took ${usual.ms} ms and the Rust engine ${rust.ms} ms\n`)
} catch (error) {
  check('the trial ran to its end', false, error instanceof Error ? error.message : String(error))
  process.stdout.write((await run('docker', ['compose', 'logs', '--tail', '40'])).text)
} finally {
  await run('docker', ['compose', '--profile', 'tools', 'down', '--volumes', '--timeout', '5'])
}
done()
