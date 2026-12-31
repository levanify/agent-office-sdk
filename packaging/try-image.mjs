import { execFile } from 'node:child_process'
import { randomBytes } from 'node:crypto'
import { cp, mkdir, mkdtemp, readFile, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { parseArgs } from 'node:util'
import { localTag, version } from './image-tag.mjs'
import { holds, kinds, signedBy, talkTo } from './talk.mjs'
import { tried } from './tried.mjs'

const { values } = parseArgs({ options: { tag: { type: 'string' } } }),
  tag = localTag(values.tag),
  from = fileURLToPath(new URL('./container/', import.meta.url)),
  at = await mkdtemp(join(tmpdir(), 'office-try-image-')),
  { check, done } = tried(),
  secret = randomBytes(24).toString('hex'),
  port = 20_000 + Math.floor(Math.random() * 20_000),
  address = `http://localhost:${port}`
const run = (command, args, env = {}) =>
  new Promise((go) => {
    execFile(command, args, { cwd: at, maxBuffer: 1e8, env: { ...process.env, ...env } }, (error, stdout, stderr) => {
      go({ isGood: error === null, text: `${stdout}${stderr}`, stdout: stdout.trim() })
    })
  })
const must = async (command, ...args) => {
  const its = await run(command, args)
  if (!its.isGood) throw new Error(`${command} ${args.join(' ')} did not succeed:\n${its.text.slice(-3000)}`)
  return its.stdout
}
const { good, agent, changes, file } = talkTo(address)
const isWell = async (its, id, what) => {
  check(`${what}: the page answers`, (await good('/')).bytes.toString('utf8').includes('<html'))
  const seen = await its.overHttp('fetch', { id, what: 'content' })
  check(`${what}: the document is there`, holds(seen, kinds.document.shows), seen)
  const picture = await its.overHttp('fetch', { id, what: 'picture' }),
    office = await file(its, id, 'office')
  check(
    `${what}: the workers draw it and write its Office file`,
    (picture.picture?.length ?? 0) > 0 && office.includes(kinds.document.part),
    picture.refused,
  )
}

try {
  const compose = await readFile(join(from, 'compose.yaml'), 'utf8')
  await writeFile(
    join(at, 'compose.yaml'),
    compose
      .replaceAll(`office-server:${version}`, `office-server:${tag}`)
      .replaceAll(`office-tools:${version}`, `office-tools:${tag}`),
  )
  await cp(join(from, 'start.sh'), join(at, 'start.sh'))
  await mkdir(join(at, 'record'))
  await writeFile(
    join(at, '.env'),
    `COMPOSE_PROJECT_NAME=office-try-image-${randomBytes(3).toString('hex')}\nOFFICE_PORT=${port}\nOFFICE_RECORD=${join(at, 'record')}\nOFFICE_PDF_PAGES=true\nHOST_APP_URL=http://localhost:1/\nHOST_APP_SECRET=${secret}\n`,
  )
  await must('./start.sh')
  const its = agent(
      signedBy(secret, address, {
        id: 'image',
        name: 'Image',
        organisation: { id: 'company', name: 'Company', role: 'admin' },
        agent: { id: 'try', name: 'Try' },
      }),
    ),
    { id } = await its.overHttp('create', { type: 'document', title: 'Kept', changeId: its.changeId() }),
    saved = await changes(its.overHttp, its, id, kinds.document.edits)
  check('a document is made and changed', saved.status === 'done', saved)
  await isWell(its, id, 'at first')
  const whole = await run(
    process.execPath,
    ['--no-env-file', '--no-install', fileURLToPath(new URL('./try.mjs', import.meta.url)), address],
    { HOST_APP_SECRET: secret },
  )
  check(`every kind of file works: ${/\d+ good, \d+ bad/.exec(whole.text)?.[0]}`, whole.isGood, whole.text)
  const server = await must('docker', 'compose', 'ps', '--quiet', 'server')
  await must('docker', 'compose', 'stop', '--timeout', '30', 'server')
  const ended = await must('docker', 'inspect', '--format', '{{.State.Status}} {{.State.ExitCode}}', server)
  check('the server ends by itself when it is told to', ended === 'exited 0', ended)
  await must('./start.sh')
  await isWell(its, id, 'after another start')
} catch (error) {
  check('the trial ran to its end', false, error instanceof Error ? error.message : String(error))
  process.stdout.write((await run('docker', ['compose', 'logs', '--tail', '40'])).text)
} finally {
  await run('docker', ['compose', '--profile', 'tools', 'down', '--volumes', '--timeout', '5'])
  await rm(at, { recursive: true, force: true, maxRetries: 5, retryDelay: 500 })
}
done()
