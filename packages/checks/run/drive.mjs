import { mkdir, mkdtemp, readdir, readFile, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { basename, extname, join, resolve } from 'node:path'
import { createInterface } from 'node:readline'
import { parseArgs } from 'node:util'
import { scratchDatabase, startLocalDatabase, startServer } from '@office/server'
import { chromium } from 'playwright-core'
import { builtPage } from '../src/beside-chat/built-pages.ts'
import { makeExampleFiles } from './example-files.mjs'

const help = `Starts the whole product with a database and files of its own, uses it in Chrome, and removes everything at the end.

It begins with the files of an invented company, or with those in a folder.

bun run drive [--files <folder>] [--size 1440x900] [--show] [step ...]

Steps, each one argument. Without any, they are read from the keyboard or a pipe, one on each line:
  open <title>         opens a file from the list          people <n>          works as the first or the second person
  click <words>        presses what has these words        click <x> <y>       presses a place on the page
  type <text>          types                               press <keys>        such as press Enter, or press Meta+z
  wait <ms>            waits                               go <path>           goes to an address, such as go /
  picture <file.png>   takes a picture                     text                prints the words on the page
  agent <action> <json>  does one action as an agent       size <w>x<h>        makes the window another size
  edit <file> <json>   edits a file as an agent: edit model [{"edit":"setCells",...}]
  errors               prints what the page reported
  line <off|on>        takes the connection of this person away, or gives it back
  slow <ms>            answers everything this person asks that much later, slow 0 ends it
  move <x y x y ...>   presses the mouse at the first place, goes to the others and lets go at the last one
  tab <n>              works in the first or the second tab of the same person
  saved                prints what the open file says about saving, such as Saved
  focus                prints what has the keyboard

The invented company has the files $folder, $model, $deck and $report. Use these words in place of their IDs.`
const { values, positionals } = parseArgs({ allowPositionals: true, options: { files: { type: 'string' }, size: { type: 'string', default: '1440x900' }, show: { type: 'boolean', default: false }, help: { type: 'boolean', default: false } } })
if (values.help) { process.stdout.write(`${help}\n`); process.exit(0) }
const say = (text) => process.stdout.write(`${text}\n`), sizeOf = (text) => { const [width, height] = text.split('x').map(Number); return { width, height } }
const kinds = new Map([['.xlsx', 'spreadsheet'], ['.xlsm', 'spreadsheet'], ['.csv', 'spreadsheet'], ['.pptx', 'deck'], ['.docx', 'document']])
const password = 'a long password for trying', people = [{ name: 'Ada', email: 'ada@example.test' }, { name: 'Ben', email: 'ben@example.test' }]

const appFolder = await builtPage('app'), folder = await mkdtemp(join(tmpdir(), 'office-drive-'))
const local = await startLocalDatabase(), database = await scratchDatabase(local.owner, local.password, () => undefined)
const port = await new Promise((done, not) => { import('node:net').then(({ createServer }) => { const probe = createServer(); probe.once('error', not); probe.listen(0, () => { const { port: free } = probe.address(); probe.close(() => done(free)) }) }, not) })
const { office, address, firstLink } = await startServer({ database: { owner: database.owner, password: database.password }, files: join(folder, 'files'), address: `http://localhost:${port}`, port, host: 'localhost', server: 'drive', appFolder })
const browser = await chromium.launch({ channel: 'chrome', headless: !values.show }), pages = [], reported = [], lines = new Map()

const lineOf = (page) => { const line = lines.get(page) ?? { late: 0, off: false, sockets: new Set() }; lines.set(page, line); return line }
async function newPerson(link, { name, email }) {
  const page = await (await browser.newContext({ viewport: sizeOf(values.size), deviceScaleFactor: 2 })).newPage()
  page.on('pageerror', (error) => reported.push(`${name}: ${error.message}`))
  page.on('console', (line) => { if (line.type() === 'error') reported.push(`${name}: ${line.text()}`) })
  await page.context().route('**/*', async (route) => { const { late } = lineOf(page); if (late > 0) await new Promise((go) => setTimeout(go, late)); await route.fallback().catch(() => undefined) })
  await page.context().routeWebSocket(/\/live/, (socket) => {
    const server = socket.connectToServer(), ends = () => { socket.close({ code: 1001 }).catch(() => undefined); server.close({ code: 1000 }).catch(() => undefined) }, mine = lineOf(page)
    const inOrder = () => { let last = Promise.resolve(); return (go) => { const { late } = mine, waited = new Promise((done) => setTimeout(done, late)); last = last.then(() => waited).then(go).catch(() => undefined) } }, toServer = inOrder(), toPage = inOrder()
    if (mine.off) { ends(); return }
    mine.sockets.add(ends)
    socket.onMessage((text) => { toServer(() => server.send(text)) })
    server.onMessage((text) => { toPage(() => socket.send(text)) })
    server.onClose(() => { toPage(() => socket.close()) })
  })
  await page.goto(link)
  await page.getByRole('textbox').first().waitFor()
  const fill = async (label, text) => { await page.getByLabel(label).first().fill(text) }
  await fill('Email address', email)
  await fill('Your name', name)
  await fill('Password', password)
  await page.getByRole('button', { name: 'Make the account' }).click()
  if (pages.length > 0) return page
  await page.getByLabel('Name of the organisation').fill('Example Company')
  await page.getByRole('button', { name: 'Continue' }).click()
  return page
}
async function asPerson(page, action, input) {
  return page.evaluate(async ([name, body]) => { const reply = await fetch(`/v1/${name}`, { method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify(body) }); return reply.json() }, [action, input])
}
const agentKeys = []
async function asAgent(action, input) {
  agentKeys[now] ??= (await pages[now].evaluate(async () => (await fetch('/v1/keys', { method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify({ name: 'Claude', onlyReads: false }) })).json())).key
  return (await fetch(`${address}/v1/${action}`, { method: 'POST', headers: { 'content-type': 'application/json', authorization: `Bearer ${agentKeys[now]}` }, body: JSON.stringify(input) })).json()
}
const tabs = new Map()
let turn = 0, now = 0
const changeId = () => `g1-drive-${turn++}`
async function putIn(page, file) {
  const type = kinds.get(extname(file).toLowerCase()), bytes = await readFile(file), up = await asPerson(page, 'upload', { name: basename(file), size: bytes.length, changeId: changeId() })
  await fetch(up.url, { method: 'PUT', body: bytes })
  const made = await asPerson(page, 'create', { type, title: basename(file, extname(file)), from: up.uploadId, changeId: changeId() })
  say(`${made.id ?? JSON.stringify(made)}  ${basename(file)}`)
}
let made
const withIds = (text) => text.replace(/\$(folder|model|deck|report)\b/g, (word, name) => made?.[name] ?? word), page = () => pages[now]
async function second() {
  const first = pages[0], reply = await first.evaluate(async (email) => (await (await fetch('/v1/invites', { method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify({ email, administrator: false }) })).json()), people[1].email)
  if (reply.url === undefined) throw new Error(`The invitation was refused: ${JSON.stringify(reply)}`)
  const page = await newPerson(reply.url, people[1])
  await page.getByText('My files').first().waitFor({ timeout: 60_000 })
  for (const id of made === undefined ? [] : [made.model, made.deck, made.report]) {
    const asked = await asPerson(first, 'share', { id, change: { kind: 'give', to: people[1].email, role: 'editor' }, changeId: changeId() })
    if (asked.status === 'done') continue
    if (asked.approvalUrl === undefined) throw new Error(`Sharing was refused: ${JSON.stringify(asked)}`)
    await first.goto(asked.approvalUrl)
    await first.getByRole('button', { name: /^Yes/ }).click()
    await first.getByText('You said yes to this').waitFor()
  }
  await first.goto(address)
  return page
}
const steps = {
  open: async (title) => { await page().getByRole('link', { name: title }).or(page().getByRole('button', { name: title })).or(page().getByText(title, { exact: true })).first().click() },
  click: async (what) => { const place = /^(\d+) (\d+)$/.exec(what); if (place !== null) await page().mouse.click(Number(place[1]), Number(place[2])); else await page().getByRole('button', { name: what }).or(page().getByRole('menuitem', { name: what })).or(page().getByRole('tab', { name: what })).or(page().getByText(what, { exact: true })).first().click({ timeout: 5_000 }) },
  type: (text) => page().keyboard.type(text),
  press: async (keys) => { for (const key of keys.split(' ')) await page().keyboard.press(key) },
  wait: (ms) => page().waitForTimeout(Number(ms)),
  go: (path) => page().goto(new URL(withIds(path), address).href),
  size: (text) => page().setViewportSize(sizeOf(text)),
  picture: async (file) => { await mkdir(join(resolve(file), '..'), { recursive: true }); await page().screenshot({ path: file }); say(resolve(file)) },
  text: async () => say(await page().locator('body').innerText()),
  errors: () => say(reported.length === 0 ? 'The page reported nothing' : reported.join('\n')),
  agent: async (words) => { const [, action, input] = /^(\S+)\s*(.*)$/s.exec(words); say(JSON.stringify(await asAgent(action, input === '' ? {} : JSON.parse(withIds(input))), null, 1)) },
  edit: async (words) => { const [, name, edits] = /^(\S+)\s*(.*)$/s.exec(words); say(JSON.stringify(await made.edit(made[name] ?? name, JSON.parse(withIds(edits)))).slice(0, 600)) },
  line: async (how) => {
    const mine = lineOf(page()), off = how === 'off'
    mine.off = off
    await page().context().setOffline(off)
    if (off) { for (const end of mine.sockets) end(); mine.sockets.clear() }
  },
  slow: (ms) => { lineOf(page()).late = Number(ms) },
  move: async (words) => {
    const numbers = words.split(' ').map(Number), places = numbers.flatMap((x, at) => at % 2 === 0 ? [[x, numbers[at + 1]]] : [])
    await page().mouse.move(...places[0])
    await page().mouse.down()
    for (const place of places.slice(1)) await page().mouse.move(...place, { steps: 8 })
    await page().mouse.up()
  },
  saved: async () => say((await page().locator('.ao-saved:visible').allInnerTexts()).join(', ') || 'No file is open'),
  focus: async () => say(await page().evaluate(() => { const on = document.activeElement; return on === null ? 'nothing' : `${on.tagName.toLowerCase()} ${on.getAttribute('aria-label') ?? on.textContent.slice(0, 60)}` })),
  tab: async (n) => {
    const own = tabs.get(now) ?? [pages[now]]
    if (own[n - 1] === undefined) { const next = own[n - 1] = await own[0].context().newPage(); await next.goto(address) }
    tabs.set(now, own)
    pages[now] = own[n - 1]
    await pages[now].bringToFront()
  },
  people: async (n) => { now = Number(n) - 1; pages[now] ??= await second() },
}
async function take(line) {
  const [, name, rest = ''] = /^\s*(\S+) ?(.*)$/s.exec(line) ?? [], step = steps[name]
  if (name === undefined) return
  if (step === undefined) throw new Error(`There is no step called ${name}. See bun run drive --help`)
  await step(name === 'type' ? rest : rest.trim())
}
try {
  const first = await newPerson(firstLink, people[0])
  pages.push(first)
  say(`The product runs at ${address}`)
  await first.waitForTimeout(1_500)
  if (values.files === undefined) made = await makeExampleFiles((name, input) => asPerson(first, name, input))
  else for (const file of (await readdir(values.files)).filter((name) => kinds.has(extname(name).toLowerCase()) && !name.startsWith('~')).sort()) await putIn(first, join(values.files, file))
  if (positionals.length > 0) for (const line of positionals) await take(line)
  else for await (const line of createInterface({ input: process.stdin })) await take(line).catch((error) => { say(error.message) })
} finally {
  await browser.close()
  await office.close()
  await database.drop()
  await rm(folder, { recursive: true, force: true })
}
