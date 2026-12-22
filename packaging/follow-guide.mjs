import { spawn } from 'node:child_process'
import { once } from 'node:events'
import { cp, mkdtemp, readFile, rm, writeFile } from 'node:fs/promises'
import { createRequire } from 'node:module'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { tried } from './tried.mjs'

const installOnly = process.argv[2] === '--install-only'
if (process.argv.length !== (installOnly ? 3 : 2)) throw new Error('Usage: follow-guide.mjs [--install-only]')
const here = fileURLToPath(new URL('.', import.meta.url))
const guide = await readFile(join(here, '../docs/guide/put-it-in-your-app.md'), 'utf8')
const begin = guide.indexOf('Save this as `package.json`:'),
  end = guide.indexOf('## Let your agent work in the files')
if (begin < 0 || end <= begin) throw new Error('Missing customer installation steps')
const steps = guide.slice(begin, end)
const folder = await mkdtemp(join(tmpdir(), 'office-guide-'))
const boss = { email: 'olga@customer.example', password: 'a long password for trying' }
const { check, done } = tried(),
  running = [],
  ours = { container: undefined },
  env = { ...process.env, npm_config_offline: 'true' }
const say = (text) => {
    process.stdout.write(`${text}\n`)
  },
  wait = (ms) => new Promise((go) => setTimeout(go, ms))

function start(command, input) {
  const child = spawn('sh', ['-c', command], { cwd: folder, env, detached: true, stdio: ['pipe', 'pipe', 'pipe'] }),
    its = { child, command, text: '', ended: false }
  for (const out of [child.stdout, child.stderr])
    out.setEncoding('utf8').on('data', (part) => {
      its.text += part
    })
  child.once('close', () => {
    its.ended = true
  })
  child.stdin.end(input)
  return its
}
async function run(command, input, tries = 8) {
  say(`      ${command}`)
  const its = start(command, input),
    [code] = await once(its.child, 'close')
  if (code === 0) return its.text
  if (tries === 0 || !its.text.includes('"refused":"again"')) throw new Error(`${command}\n${its.text}`)
  say('      the server says that it is busy, and to try again in a minute')
  await wait(15_000)
  return run(command, input, tries - 1)
}
async function runOn(command) {
  say(`      ${command}   (goes on)`)
  const its = start(command)
  running.push(its)
  return its
}
async function until(what, its, seconds = 400) {
  for (let i = 0; i < seconds * 4; i++) {
    const found = await what()
    if (found !== undefined && found !== false) return found
    if (its?.ended) break
    await wait(250)
  }
  throw new Error(`Waited in vain. ${its?.command ?? ''}\n${its?.text ?? ''}`)
}
const answers = (address, its) =>
  until(
    () =>
      fetch(address).then(
        () => true,
        () => undefined,
      ),
    its,
  )
async function post(path, body, cookie) {
  const answer = await fetch(`http://localhost:4200${path}`, {
      method: 'POST',
      headers: {
        'content-type': 'application/json',
        accept: 'application/json, text/event-stream',
        origin: 'http://localhost:4200',
        ...cookie,
      },
      body: JSON.stringify(body),
    }),
    said = await answer.json()
  if (said.error?.refused === 'again') {
    await wait(15_000)
    return post(path, body, cookie)
  }
  if (!answer.ok) throw new Error(`${path}: ${JSON.stringify(said)}`)
  return said
}
async function opensTheLink(its) {
  const link = await until(() => /http\S+#key=\S+/.exec(its.text)?.[0], its),
    { arrival } = await post('/sign-in/new', { key: new URL(link).hash.slice('#key='.length), name: 'Olga', ...boss })
  await post('/sign-in/found', { arrival, name: 'Customer' })
}
async function carryOut(command, isLeftRunning) {
  if (command.startsWith('docker run')) {
    ours.container = (await run(command)).trim().split('\n').at(-1)
    await until(() =>
      run(`docker exec ${ours.container} pg_isready --host 127.0.0.1 --username office_owner`).then(
        () => true,
        () => undefined,
      ),
    )
    return ''
  }
  if (!isLeftRunning)
    return run(command, command.includes('office-signing-key') ? `${boss.email}\n${boss.password}\n` : undefined)
  const its = await runOn(command)
  if (command.includes('office.ts')) await opensTheLink(its)
  if (command.includes('app-server.ts')) await answers('http://127.0.0.1:4311', its)
  if (command.includes('vite')) await answers('http://localhost:4310', its)
  return ''
}
async function follow() {
  const said = { address: undefined }
  const install = 'bun install --ignore-scripts'
  const typecheck = 'bun --no-env-file --no-install check --no-script --all --no-pretty'
  const pending = [install, typecheck]
  for (const [, before, kind, block] of steps.matchAll(/([^\n]*)\n\n```(\w*)\n([\s\S]*?)```/g)) {
    const file = /[Ss]ave this as `([\w.-]+)`:$/.exec(before)?.[1]
    if (file !== undefined) {
      if (!installOnly || file !== '.env') await writeFile(join(folder, file), block)
      continue
    }
    if (kind !== 'sh') throw new Error('The guide does not say where this block belongs')
    const command = block.trim()
    if (installOnly) {
      if (command === pending[0]) {
        await run(command === install ? 'bun install --offline --ignore-scripts' : typecheck)
        pending.shift()
      }
      continue
    }
    const text = await carryOut(command, before.includes('a terminal window of its own'))
    said.address = /http:\/\/localhost:4310\/\?file=\S+/.exec(text)?.[0] ?? said.address
  }
  if (installOnly)
    check(
      'the guide installs from local archives and the example passes strict type checking',
      pending.length === 0,
      pending,
    )
  return said.address
}
async function seesIt(address) {
  const { chromium } = createRequire(join(here, '../packages/checks/package.json'))('playwright-core')
  const browser = await chromium.launch({ channel: 'chrome', headless: true }),
    page = await browser.newPage({ viewport: { width: 1280, height: 800 } }),
    wrong = [],
    logged = []
  page.setDefaultTimeout(120_000)
  page.on('response', (answer) => {
    if (answer.status() >= 400) logged.push(`${answer.status()} ${answer.url()}`)
  })
  page.on('pageerror', (error) => {
    wrong.push(error.message)
  })
  page.on('console', (line) => {
    logged.push(line.text())
  })
  try {
    await page.goto(address)
    await page.locator('.chat').getByText('Budget', { exact: true }).click()
    const grid = page.locator('.beside canvas').first()
    await grid.waitFor()
    await wait(1_000)
    const { x, y } = await grid.boundingBox()
    await page.mouse.click(x + 120, y + 200)
    await page.keyboard.type('Typed by Nia')
    await page.keyboard.press('Enter')
    await wait(2_000)
    await page.getByText('Ask about the selection').click()
    await wait(500)
    check('the page has no errors', wrong.length === 0, wrong)
    check(
      'the chat learns what is selected',
      logged.some((text) => /at revision \d+$/.test(text)),
      logged.slice(-3),
    )
    if (process.env.GUIDE_PICTURE !== undefined) await page.screenshot({ path: process.env.GUIDE_PICTURE })
  } catch (error) {
    throw new Error(
      `${error.message}\nThe page says: ${(await page.locator('body').innerText()).slice(0, 500)}\n${[...wrong, ...logged].slice(-5).join('\n')}`,
    )
  } finally {
    await browser.close()
  }
}

try {
  await cp(join(here, 'dist/archives'), join(folder, 'archives'), { recursive: true })
  if (installOnly) {
    await follow()
  } else {
    await run(
      'test -z "$(docker ps --all --quiet --filter name=^customer-database$)$(docker volume ls --quiet --filter name=^customer-database$)"',
    ).catch(() => {
      throw new Error(
        'There is already a container or a volume called customer-database on this computer. It is not ours, so this stops here',
      )
    })
    const address = await follow()
    check('the steps of the guide work from an empty folder, as they are written', address !== undefined)
    await seesIt(address)
    const token = await fetch('http://localhost:4310/office-token', { method: 'POST' }).then((answer) => answer.text()),
      mine = { authorization: `Bearer ${token}` },
      read = await post('/v1/fetch', { id: new URL(address).searchParams.get('file'), what: 'content' }, mine),
      cells = JSON.stringify(read)
    check(
      'the total is calculated, and what Nia typed on the page is saved',
      cells.includes('200') && cells.includes('Typed by Nia'),
      read,
    )
    const {
        result: { resources },
      } = await post('/mcp', { jsonrpc: '2.0', id: 1, method: 'resources/list', params: {} }, mine),
      [view] = resources
    const {
      result: {
        contents: [shown],
      },
    } = await post('/mcp', { jsonrpc: '2.0', id: 2, method: 'resources/read', params: { uri: view?.uri } }, mine)
    check(
      'the installed package has the view inside a chat, in one piece',
      shown.mimeType.startsWith('text/html') &&
        shown.text.length > 10_000 &&
        !/<(script|link)[^>]+(src|href)=/.test(shown.text),
      [shown.mimeType, shown.text.length],
    )
  }
} catch (error) {
  check(error instanceof Error ? error.message : String(error), false)
  for (const { command, text } of running) say(`--- ${command}\n${text.slice(-1500)}`)
} finally {
  for (const { child } of running) {
    try {
      process.kill(-child.pid, 'SIGTERM')
    } catch (error) {
      if (error.code !== 'ESRCH') throw error
    }
  }
  if (ours.container !== undefined) {
    await run(`docker rm --force ${ours.container}`)
    await run('docker volume rm customer-database')
  }
  await rm(folder, { recursive: true, force: true, maxRetries: 5, retryDelay: 500 })
}
done()
