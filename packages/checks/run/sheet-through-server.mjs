import { execFile, spawn } from 'node:child_process'
import { randomBytes } from 'node:crypto'
import { cp, mkdtemp, rm, writeFile } from 'node:fs/promises'
import { createServer } from 'node:net'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { promisify } from 'node:util'
import { signHostPerson } from '@agent-access/client'
import { chromium } from 'playwright-core'
import { builtPage } from '../src/beside-chat/built-pages.ts'
import { makeExampleModel } from './example-files.mjs'

// bun --no-env-file --no-install packages/checks/run/sheet-through-server.mjs [folder for pictures]
// With ONLY='E12 N12' in the environment, only the scenarios whose names begin so.
// The way of docs/guide/run-it.md, "Without our container": our app built, a Postgres of its own, app/src/server/serve.ts as a program, and two people whom an application signs in, in two Chrome windows.
const [pictures] = process.argv.slice(2),
  root = fileURLToPath(new URL('../../../', import.meta.url)),
  folder = await mkdtemp(join(tmpdir(), 'sheet-served-')),
  mod = process.platform === 'darwin' ? 'Meta' : 'Control',
  run = promisify(execFile)
const freePort = () =>
    new Promise((done) => {
      const probe = createServer()
      probe.listen(0, '127.0.0.1', () => {
        const { port } = probe.address()
        probe.close(() => done(port))
      })
    }),
  pause = (ms) => new Promise((go) => setTimeout(go, ms))
const built = await builtPage('app'),
  served = join(root, 'app/dist')
await rm(served, { recursive: true, force: true })
await cp(built, served, { recursive: true })
const secret = randomBytes(24).toString('hex'),
  databasePort = await freePort(),
  port = await freePort(),
  container = `sheet-served-${process.pid}`,
  address = `http://localhost:${port}`
let problems = 0,
  shots = 0,
  server,
  browser,
  said = ''
const reported = [],
  test = (ok, text) => {
    if (!ok) problems++
    console.log(`  ${ok ? 'passes ' : 'PROBLEM'}  ${text}`)
  }
async function startAll() {
  const passwordFile = join(folder, 'password')
  await writeFile(passwordFile, secret, { mode: 0o644 })
  await run('docker', [
    'run',
    '--detach',
    '--rm',
    '--pull',
    'never',
    '--name',
    container,
    '--tmpfs',
    '/var/lib/postgresql/data',
    '--publish',
    `127.0.0.1:${databasePort}:5432`,
    '--volume',
    `${passwordFile}:/run/password:ro`,
    '--env',
    'POSTGRES_USER=office_owner',
    '--env',
    'POSTGRES_DB=office',
    '--env',
    'POSTGRES_PASSWORD_FILE=/run/password',
    'postgres:16',
  ])
  for (let i = 0, good = 0; good < 3; i++) {
    const up = await run('docker', [
      'exec',
      container,
      'pg_isready',
      '-h',
      '127.0.0.1',
      '-U',
      'office_owner',
      '-d',
      'office',
    ]).then(
      () => true,
      () => false,
    )
    good = up ? good + 1 : 0
    if (i > 120) throw new Error('The database did not start')
    await pause(400)
  }
  server = spawn(process.execPath, ['app/src/server/serve.ts'], {
    cwd: root,
    stdio: ['ignore', 'pipe', 'pipe'],
    env: {
      PATH: process.env.PATH,
      HOME: process.env.HOME,
      OFFICE_DATABASE: `postgres://office_owner@localhost:${databasePort}/office`,
      OFFICE_DATABASE_PASSWORD_FILE: passwordFile,
      OFFICE_FILES: join(folder, 'files'),
      OFFICE_ADDRESS: address,
      OFFICE_PORT: String(port),
      HOST_APP_URL: 'http://localhost:1/',
      HOST_APP_SECRET: secret,
    },
  })
  for (const part of [server.stdout, server.stderr])
    part.on('data', (text) => {
      said += text
    })
  for (let i = 0; i < 900; i++) {
    if (said.includes(`Open ${address}`)) return
    if (server.exitCode !== null) break
    await pause(200)
  }
  throw new Error(`The server did not start: ${said.slice(0, 500)}`)
}
async function newPerson(name, role) {
  const context = await browser.newContext({
      viewport: { width: 1440, height: 860 },
      locale: 'en-GB',
      permissions: ['clipboard-read', 'clipboard-write'],
    }),
    page = await context.newPage()
  page.setDefaultTimeout(8_000)
  page.on('pageerror', (e) => reported.push(`${name}: ${e.message}`))
  const token = await signHostPerson(secret, address, {
    id: name.toLowerCase(),
    name,
    organizations: [{ id: 'example', name: 'Example Company', role }],
  })
  await page.goto(`${address}/access/enter?${new URLSearchParams({ token, return: '/' })}`)
  await page.getByText('My files').first().waitFor()
  return page
}
const post = (page, path, body) =>
  page.evaluate(
    async ([where, input]) =>
      (
        await fetch(`/v1/${where}`, {
          method: 'POST',
          headers: { 'content-type': 'application/json' },
          body: JSON.stringify(input),
        })
      ).json(),
    [path, body],
  )
const picture = async (page, title) => {
  if (pictures !== undefined)
    await page.screenshot({ path: `${pictures}/served-${String(++shots).padStart(2, '0')}-${title}.png` })
}
const goTo = async (page, at) => {
  const box = page.getByLabel('Go to a cell or a name')
  await box.fill(at)
  await box.press('Enter')
  await page.waitForTimeout(60)
}
const keys = async (page, list) => {
  for (const key of list.split(' ')) await page.keyboard.press(key.replace('Mod', mod))
}
const type = async (page, at, text) => {
  await goTo(page, at)
  await page.keyboard.type(text)
  await page.keyboard.press('Enter')
}
const menu = async (page, name, item) => {
  await page.getByRole('button', { name, exact: true }).click()
  await page.getByRole('menuitem', { name: item }).filter({ visible: true }).first().click()
  await page.waitForTimeout(100)
}
const button = (page, name) =>
    page.getByRole('button', { name, exact: true }).filter({ visible: true }).first().click(),
  choose = (page, name, value) => page.getByRole('combobox', { name, exact: true }).first().selectOption(value)
const seen = (page) =>
  page.evaluate(() =>
    Object.fromEntries(
      [...document.querySelectorAll('[role=gridcell]')]
        .filter((c) => c.textContent !== '')
        .map((c) => {
          const [, r, n] = /-r(\d+)c(\d+)$/.exec(c.id)
          return [`${String.fromCharCode(64 + Number(n))}${r}`, c.textContent.trim()]
        }),
    ),
  )
const word = (page) => page.evaluate(() => document.querySelector('.ao-status-word')?.textContent),
  ready = async (page) => {
    await page.locator('textarea.ao-sheet-field').waitFor({ state: 'attached' })
    await page.waitForTimeout(150)
    await page
      .waitForFunction(() => document.querySelector('.ao-status-word')?.textContent === 'Ready', undefined, {
        timeout: 8_000,
      })
      .catch(() => undefined)
  }
const until = async (page, look, must, ms = 8_000) => {
  for (const end = Date.now() + ms; ; await page.waitForTimeout(80)) {
    const is = await look(page)
    if (must(is) || Date.now() > end) return is
  }
}
const cell = (at) => async (page) => (await seen(page))[at],
  dialog = (page) =>
    page
      .locator('dialog')
      .first()
      .textContent({ timeout: 300 })
      .catch(() => ''),
  leave = async (page) => {
    for (let i = 0; i < 3; i++) await page.keyboard.press('Escape')
    const close = page.locator('.ao-panel').getByRole('button', { name: 'Close', exact: true })
    if ((await close.count()) > 0) await close.first().click()
  }
const only = process.env.ONLY?.split(' ')
async function scenario(name, go, people) {
  if (only !== undefined && !only.some((id) => name.includes(id))) return
  console.log(name)
  try {
    await go()
  } catch (error) {
    test(false, String(error).slice(0, 600))
    for (const page of people) {
      await picture(page, 'problem')
    }
  }
  for (const page of people) await leave(page).catch(() => undefined)
}
try {
  await startAll()
  browser = await chromium.launch({ channel: 'chrome', headless: true })
  const ada = await newPerson('Ada', 'admin'),
    { model, folder: shared, edit, good } = await makeExampleModel((name, input) => post(ada, name, input))
  const ben = await newPerson('Ben', 'member')
  const gives = async (role, id = model) => {
    const asked = await post(ada, 'share', {
      id,
      change: { kind: 'give', to: 'member:example:ben', role },
      changeId: `g1-share-${role}-${Date.now()}`,
    })
    if (asked.approvalUrl === undefined) return asked
    const asking = asked.approvalUrl.split('/').at(-1)
    return post(ada, 'decide', {
      id: asking,
      decisions: [{ item: asking, choice: 'approve' }],
      changeId: `g1-decide-${Date.now()}`,
    })
  }
  const given = await gives('editor')
  if (given.error !== undefined)
    throw new Error(`The folder could not be shared: ${JSON.stringify(given).slice(0, 400)}`)
  const { url } = await good('open', { id: model }),
    kept = async (place) => (await good('fetch', { id: model, what: 'content', place })).cells,
    both = [ada, ben],
    valueOf = async (at) => (await kept(at))[0][0]?.value
  await ada.goto(url)
  await ben.goto(url)
  for (const page of both) {
    await ready(page)
    await page.getByRole('tab', { name: 'Assumptions' }).click()
  }
  await picture(ada, 'opened')

  await scenario(
    'C01 both people type, and each sees the results of the other',
    async () => {
      await type(ada, 'Assumptions!B5', '500')
      const there = await until(ben, cell('B5'), (v) => v === '500.0')
      test(there === '500.0', `Ben sees what Ada typed: ${there}`)
      await ben.getByRole('tab', { name: 'Model' }).click()
      const result = await until(ben, cell('C4'), (v) => v === '500.0')
      test(result === '500.0', `and the results that follow: ${result}`)
      await Promise.all([type(ada, 'Assumptions!B6', '10%'), type(ben, 'Model!A20', 'From Ben')])
      await ready(ada)
      await ready(ben)
      test(
        (await valueOf('Assumptions!B6')) === 0.1 && (await valueOf('Model!A20')) === 'From Ben',
        'What both typed at the same moment is on the server',
      )
      const grown = await until(ben, cell('D4'), (v) => v === '550.0')
      test(grown === '550.0', `A formula follows on the screen of the other: ${grown}`)
    },
    both,
  )
  await scenario(
    'E12 the keys go back to the sheet when a dialog closes',
    async () => {
      const typed = async (way, text, close) => {
        await goTo(ada, 'Model!J25')
        await menu(ada, 'Formulas', 'Find an input')
        await ada.locator('dialog').waitFor()
        await close()
        await ada.locator('dialog').waitFor({ state: 'detached' })
        await ada.waitForTimeout(80)
        await ada.keyboard.type(text)
        await ada.keyboard.press('Enter')
        await ready(ada)
        const is = await until(
          ada,
          () => valueOf('Model!J25'),
          (v) => v === text,
          3_000,
        )
        test(is === text, `${way}, and the next words go into the cell: ${is}`)
        await picture(ada, 'keys-back')
      }
      await typed('Cancel', 'after cancel', () => button(ada, 'Cancel'))
      await typed('Escape', 'after escape', () => keys(ada, 'Escape'))
      await goTo(ada, 'Model!J26')
      await menu(ada, 'Insert and delete', 'Link')
      await ada.locator('dialog').waitFor()
      await choose(ada, 'Leads to', 'inside')
      await ada.getByLabel('Cells or a name').fill('Assumptions!B5')
      await button(ada, 'Save')
      await ready(ada)
      await ada.keyboard.type('after saving')
      await ada.keyboard.press('Enter')
      await ready(ada)
      test((await valueOf('Model!J26')) === 'after saving', 'Save, and the next words go into the cell as well')
      await edit(model, [{ edit: 'clearCells', range: 'Model!J25:J26', what: 'everything' }])
    },
    both,
  )
  await scenario(
    'E01 a row goes in above a cell where somebody is typing',
    async () => {
      await goTo(ada, 'Model!D6')
      await ada.keyboard.type('=D4*')
      await edit(model, [{ edit: 'insertRows', before: 'Model!5', count: 1 }])
      await until(
        ada,
        (p) => p.evaluate(() => document.querySelector('textarea.ao-sheet-field').value),
        () => true,
      )
      await ada.waitForTimeout(600)
      await ada.keyboard.type('0.2')
      await ada.keyboard.press('Enter')
      await ready(ada)
      test(
        (await valueOf('Model!D7')) === 110,
        `The typed formula lands in its own row, which moved: ${await valueOf('Model!D7')}`,
      )
      await keys(ada, 'Mod+z')
      await ready(ada)
      const field = (page) => page.evaluate(() => document.querySelector('textarea.ao-sheet-field').value),
        placeOf = (page) => Promise.resolve(new URL(page.url()).searchParams.get('place') ?? '')
      await edit(model, [{ edit: 'deleteRows', rows: 'Model!5:5' }])
      await ready(ada)
      await goTo(ada, 'Model!J26')
      const first = await until(ada, placeOf, (t) => t === 'Model!J26', 3_000)
      await edit(model, [{ edit: 'insertRows', before: 'Model!5', count: 1 }])
      const next = await until(ada, placeOf, (t) => t === 'Model!J27', 3_000)
      test(next === 'Model!J27', `The chat is told where the chosen cell is now: ${first}, then ${next}`)
      await ada.keyboard.type('=$D$7+D4')
      await edit(model, [{ edit: 'insertRows', before: 'Model!5', count: 1 }])
      const follows = await until(ada, field, (t) => t === '=$D$8+D4', 3_000)
      test(follows === '=$D$8+D4', `A half typed formula follows its cells: ${follows}`)
      await ada.keyboard.press('Escape')
      await edit(model, [{ edit: 'deleteRows', rows: 'Model!5:5' }])
      await ready(ada)
      await edit(model, [{ edit: 'deleteRows', rows: 'Model!5:5' }])
      await ready(ada)
    },
    both,
  )
  await scenario(
    'D1 half a thought, another tab, and back',
    async () => {
      const family = () =>
        ada.evaluate(() => {
          const shown = getComputedStyle(document.querySelector('.ao-cell-text'))
            .fontFamily.split(',')[0]
            .replaceAll('"', '')
          return [shown, [...document.fonts].some((face) => face.family.replaceAll('"', '') === shown)]
        })
      await goTo(ada, 'Model!B22')
      await ada.keyboard.type('half a thou')
      const before = await family()
      await ada.getByText('My files', { exact: true }).first().click()
      await ada.locator('.ao-sheet').waitFor({ state: 'hidden' })
      const saved = await until(
        ben,
        () => valueOf('Model!B22'),
        (v) => v === 'half a thou',
        3_000,
      )
      test(
        saved === 'half a thou',
        `What was half typed is saved when the person goes to another part of the app: ${saved}`,
      )
      await ada.locator('.ao-open-tab').getByText('Halden Foods model').click()
      await ready(ada)
      await ada.waitForTimeout(500)
      await ada.getByRole('textbox', { name: 'Cell B22' }).press('F2')
      const after = await family()
      test(after[1] && after[0] === before[0], `Back there, the person goes on in the same font: ${after}`)
      await picture(ada, 'half-typed')
      await ada.keyboard.type('ght')
      await ada.keyboard.press('Enter')
      await ready(ada)
      test((await valueOf('Model!B22')) === 'half a thought', 'and the thought is finished')
      await edit(model, [{ edit: 'clearCells', range: 'Model!B22' }])
    },
    both,
  )
  await scenario(
    'E04 two people in one cell',
    async () => {
      await goTo(ada, 'Model!B20')
      await ada.keyboard.type('mine')
      await ada.waitForTimeout(700)
      await goTo(ben, 'Model!B20')
      await ben.keyboard.type('also')
      const asked = await until(ben, dialog, (t) => t !== '')
      test(/typing in this cell/.test(asked), `Ben is told that Ada is typing there: ${asked.slice(0, 90)}`)
      await picture(ben, 'held')
      await ben
        .getByRole('button', { name: 'Leave it out' })
        .click()
        .catch(() => keys(ben, 'Escape'))
      await ada.keyboard.press('Enter')
      await ready(ada)
      test((await valueOf('Model!B20')) === 'mine', 'The first one keeps the cell')
    },
    both,
  )
  await scenario(
    'E06 many cells at once, and one of them changed by somebody else meanwhile',
    async () => {
      const four = async (from) =>
        (
          await Promise.all(
            [0, 1, 2, 3].map(async (i) => (await valueOf(`Model!J${from + i}`).catch(() => null)) ?? ''),
          )
        ).join()
      await edit(model, [{ edit: 'setCells', at: 'Model!J40', values: [[1], [2], [3], [4]] }])
      await ready(ada)
      await goTo(ada, 'Model!J40:J43')
      await ada.keyboard.type('7')
      await edit(model, [{ edit: 'setCells', at: 'Model!J42', values: [[900]] }])
      await edit(model, [{ edit: 'insertRows', before: 'Model!38', count: 1 }])
      await ada.waitForTimeout(700)
      await keys(ada, 'Control+Enter')
      const told = await until(ada, dialog, (t) => t !== '', 20_000)
      await ada.waitForTimeout(400)
      test(
        told !== '' && (await four(41)) === '1,2,900,4',
        `Ctrl and Enter do not cover the number of somebody else: ${await four(41)}, "${told.slice(0, 60)}"`,
      )
      await ada
        .getByRole('button', { name: 'Leave it out' })
        .click({ timeout: 2_000 })
        .catch(() => keys(ada, 'Escape'))
      await edit(model, [{ edit: 'setCells', at: 'Model!K41', values: [['=J41*2']] }])
      await goTo(ada, 'Model!K41')
      await menu(ada, 'Formulas', 'Find an input')
      await ada.getByLabel('Equal to').fill('50')
      await ada.getByLabel('By changing').fill('J41')
      await edit(model, [{ edit: 'setCells', at: 'Model!J41', values: [[901]] }])
      await ada.waitForTimeout(700)
      await button(ada, 'Find it')
      const lost = await until(
        ada,
        (p) =>
          p
            .locator('dialog, .ao-lost')
            .first()
            .textContent({ timeout: 300 })
            .catch(() => ''),
        (t) => t !== '',
        120_000,
      )
      if (lost === '') await picture(ada, 'nothing-asked')
      await ada.waitForTimeout(400)
      test(
        lost !== '' && (await four(41)) === '901,2,900,4',
        `Nor does a dialog that was open: ${await four(41)}, "${lost.slice(0, 90)}"`,
      )
      await ada
        .getByRole('button', { name: 'Leave it out' })
        .click({ timeout: 2_000 })
        .catch(() => keys(ada, 'Escape'))
      await edit(model, [
        { edit: 'deleteRows', rows: 'Model!38:38' },
        { edit: 'clearCells', range: 'Model!J40:K43', what: 'everything' },
      ])
      await ready(ada)
    },
    both,
  )
  await scenario(
    'S14 S25 rules, made by one and seen by the other',
    async () => {
      await goTo(ada, 'Model!C13:G13')
      await menu(ada, 'Data', 'Conditional formats')
      await button(ada, 'Add a rule for the chosen cells')
      await choose(ada, 'Change the look of', 'colourScale')
      await button(ada, 'Add')
      await ready(ada)
      await goTo(ben, 'Model!C13')
      await menu(ben, 'Data', 'Conditional formats')
      const there = await until(
        ben,
        (p) => p.locator('.ao-rule').count(),
        (n) => n === 1,
      )
      test(there === 1, 'Ben has the rule in his list')
      await goTo(ben, 'Assumptions!B10')
      await menu(ben, 'Data', 'Rules for typing')
      await button(ben, 'Add a rule for the chosen cells')
      await choose(ben, 'The cells take', 'number')
      await choose(ben, 'It is', 'between')
      await ben.getByLabel('From', { exact: true }).fill('0%')
      await ben.getByLabel('To', { exact: true }).fill('50%')
      await button(ben, 'Add')
      await ready(ben)
      await ada.waitForTimeout(400)
      await type(ada, 'Assumptions!B10', '90%')
      const no = await until(ada, dialog, (t) => t !== '', 2_000)
      test(no !== '', `Ada cannot type outside the rule of Ben: ${no.slice(0, 90)}`)
      await keys(ada, 'Escape')
      await ready(ada)
      test((await valueOf('Assumptions!B10')) === 0.25, 'and the old number stays')
    },
    both,
  )
  await scenario(
    'D12 a chart from the chosen cells, changed by both',
    async () => {
      await goTo(ada, 'Model!A3:G4')
      await menu(ada, 'Insert and delete', 'Chart')
      await button(ada, 'Add')
      await ready(ada)
      await choose(ada, 'Kind', 'line')
      await ready(ada)
      const title = ada.getByRole('textbox', { name: 'Title', exact: true }).first()
      await title.fill('Revenue')
      await title.press('Enter')
      await ready(ada)
      await picture(ada, 'chart')
      const charts = async () => await good('fetch', { id: model, what: 'outline' }),
        text = JSON.stringify(await charts())
      if (pictures !== undefined) await writeFile(`${pictures}/outline.json`, text)
      test(/line/i.test(text), 'The chart is on the server')
      await goTo(ben, 'Model!I30')
      await picture(ben, 'chart-of-ada')
      const here = await until(
          ada,
          (p) => Promise.resolve(new URL(p.url()).searchParams.get('place') ?? ''),
          (t) => /Chart/.test(t),
          3_000,
        ),
        at = await post(ada, 'fetch', { id: model, what: 'outline', place: here })
      test(
        /Revenue/.test(JSON.stringify(at)) && at.error === undefined,
        `U05 the place of the chosen chart is "${here}", and the server finds the chart there: ${JSON.stringify(at).slice(0, 300)}`,
      )
      await ben.goto(`${address}/files/${model}?place=${encodeURIComponent(here)}`)
      await ready(ben)
      await ben.waitForTimeout(400)
      await picture(ben, 'chart-by-address')
      test(new URL(ben.url()).searchParams.get('place') === here, 'The address opens the file with that chart chosen')
      await ada.locator('textarea.ao-sheet-field').focus()
      await keys(ada, 'Mod+z Mod+z Mod+z')
      await ready(ada)
      await ada.waitForTimeout(500)
      await picture(ada, 'chart-undone')
      test(!/"title":"Revenue"/.test(JSON.stringify(await charts())), 'Three times undo takes the chart away again')
    },
    both,
  )
  await scenario(
    'N12 the tools that need the server to calculate',
    async () => {
      await goTo(ada, 'Model!G7')
      await menu(ada, 'Formulas', 'Find an input')
      await ada.getByLabel('Equal to').fill('150')
      await ada.getByLabel('By changing').fill('Assumptions!B7')
      await button(ada, 'Find it')
      await ready(ada)
      const said = await dialog(ada)
      if (said !== '') throw new Error(`Find an input was refused: ${said}`)
      const found = await until(ada, cell('G7'), (v) => v === '150.0')
      test(found === '150.0', `An input is found: EBITDA ${found} with ${await valueOf('Assumptions!B7')}`)
      await keys(ada, 'Mod+z')
      const old = await until(
        ada,
        () => valueOf('Assumptions!B7'),
        (v) => v === 0.385,
      )
      test(old === 0.385, `Undo brings the old input back: ${old}`)
      await edit(model, [
        {
          edit: 'setCells',
          at: 'Assumptions!E5',
          values: [
            ['=Model!C18', 0.02, 0.03],
            [0.08, null, null],
            [0.09, null, null],
          ],
        },
      ])
      await goTo(ada, 'Assumptions!E5:G7')
      await menu(ada, 'Formulas', 'Sensitivity')
      await ada.getByLabel('Values along the top go into').fill('B12')
      await ada.getByLabel('Values down the left go into').fill('B11')
      await button(ada, 'Make it')
      await ready(ada)
      const four = async () => ['F6', 'G6', 'F7', 'G7'].map((at) => at),
        results = await until(
          ada,
          async (p) => {
            const all = await seen(p)
            return (await four()).map((at) => all[at])
          },
          (all) => all.every((v) => v !== undefined && v !== ''),
        )
      test(new Set(results).size === 4, `A sensitivity table fills itself: ${results.join(', ')}`)
      await picture(ada, 'sensitivity')
    },
    both,
  )
  await scenario(
    'L01 L02 numbers and sources from other files',
    async () => {
      const other = (
        await good('create', { type: 'spreadsheet', title: 'Interest rates', in: shared, changeId: 'g1-rates-1' })
      ).id
      await edit(other, [{ edit: 'setCells', at: 'Sheet1!A1', values: [['Rate', 0.087]] }])
      await gives('viewer', other)
      await ada.waitForTimeout(1_500)
      await goTo(ada, 'Assumptions!B11')
      await menu(ada, 'Insert and delete', 'Number from another file')
      await ada.getByRole('textbox', { name: 'Find a spreadsheet' }).fill('Interest')
      await ada.getByRole('button', { name: 'Find', exact: true }).click()
      await ada.getByRole('combobox', { name: 'Spreadsheet' }).waitFor()
      await ada.getByRole('textbox', { name: 'Its cells' }).fill('Sheet1!B1')
      await picture(ada, 'link')
      await button(ada, 'Link')
      await ready(ada)
      const refused = await dialog(ada)
      if (refused !== '') {
        console.log(`           asked first: ${refused.slice(0, 120)}`)
        const yes = ada.getByRole('button', { name: 'Do it anyway' })
        if ((await yes.count()) > 0) {
          await yes.click()
          await ready(ada)
        }
      }
      test((await kept('Assumptions!B11'))[0][0]?.value === 0.087, 'The linked number is in the cell')
      await edit(other, [{ edit: 'setCells', at: 'Sheet1!B1', values: [[0.1]] }])
      const foot = ada.getByRole('button', { name: 'One linked number has changed' }),
        footed = await until(
          ada,
          () => foot.count(),
          (n) => n === 1,
          40_000,
        )
      test(footed === 1, 'The status line says that a linked number has changed')
      await picture(ada, 'link-changed')
      const update = ada.getByRole('button', { name: 'Update one number' }),
        told = await until(
          ada,
          () => update.count(),
          (n) => n === 1,
          30_000,
        )
      test(told === 1, 'The panel says that the number has changed')
      if (told === 1) {
        await update.click()
        await ready(ada)
        test(
          (await until(
            ada,
            () => valueOf('Assumptions!B11'),
            (v) => v === 0.1,
          )) === 0.1,
          'and takes the new one',
        )
        test(
          (await until(
            ada,
            () => foot.count(),
            (n) => n === 0,
            20_000,
          )) === 0,
          'and the status line is quiet again',
        )
      }
      await goTo(ada, 'Assumptions!B13')
      await button(ada, 'Add a source for the chosen cell')
      await ada.getByRole('textbox', { name: 'Web page' }).fill('example.com/report')
      await ada.getByRole('textbox', { name: 'What it says there' }).fill('Net debt 96.4')
      await button(ada, 'Save')
      await ready(ada)
      await goTo(ben, 'Assumptions!B13')
      await menu(ben, 'Data', 'Links and sources')
      const source = await until(
        ben,
        (p) =>
          p
            .locator('.ao-panel')
            .textContent()
            .catch(() => ''),
        (t) => t.includes('Net debt 96.4'),
      )
      test(source.includes('Net debt 96.4'), 'Ben sees where the number comes from')
      await picture(ben, 'sources')
    },
    both,
  )
  await scenario(
    'C04 a discussion about a cell',
    async () => {
      await goTo(ben, 'Model!G4')
      await menu(ben, 'Insert and delete', 'Comment')
      await ben.getByLabel('Write a comment').fill('Is this too high?')
      await button(ben, 'Comment')
      await ready(ben)
      await goTo(ada, 'Model!G4')
      await menu(ada, 'Insert and delete', 'Comment')
      await until(
        ada,
        (p) => p.locator('.ao-thread').count(),
        (n) => n === 1,
      )
      await ada.getByLabel('Reply').first().fill('It is the plan')
      await button(ada, 'Reply')
      await ready(ada)
      const words = await until(
        ben,
        (p) => p.locator('.ao-panel').textContent(),
        (t) => t.includes('It is the plan'),
      )
      test(/Ben.*Is this too high\?.*Ada.*It is the plan/s.test(words), 'Both are in the discussion, with their names')
      test(
        (await ben
          .locator('.ao-said-by', { hasText: 'It is the plan' })
          .getByRole('button', { name: 'Change' })
          .count()) === 0,
        'Ben cannot change what Ada said',
      )
    },
    both,
  )
  await scenario(
    'E05 without a connection, and a change that is refused afterwards',
    async () => {
      await goTo(ada, 'Assumptions!D7')
      await ada.context().setOffline(true)
      await ada.waitForTimeout(500)
      await type(ada, 'Assumptions!D7', 'typed offline')
      await type(ada, 'Assumptions!D8', 'this one too')
      await edit(model, [{ edit: 'setCells', at: 'Model!A21', values: [['while Ada was away']] }]).catch(async () => {
        await post(ben, 'fetch', { id: model, what: 'outline' })
      })
      const offline = await until(ada, word, (t) => /^Offline/.test(t ?? ''), 30_000)
      test(/2 changes are waiting/.test(offline), `The status line says: ${offline}`)
      await picture(ada, 'offline')
      await type(ben, 'Model!A21', 'while Ada was away')
      await ready(ben)
      await goTo(ben, 'Assumptions!A1')
      await menu(ben, 'Data', 'Protect')
      await button(ben, 'Protect')
      await ready(ben)
      await ada.context().setOffline(false)
      const told = [],
        first = await until(ada, dialog, (t) => t !== '', 30_000)
      await picture(ada, 'lost')
      for (let i = 0; i < 4 && (await until(ada, dialog, (t) => t !== '', 600)) !== ''; i++) {
        told.push(await ada.locator('dialog .ao-kept-text').first().textContent())
        await button(ada, 'Leave it out')
        await ada.waitForTimeout(250)
      }
      test(
        /protected/.test(first) && told.join() === 'typed offline,this one too',
        `Ada is asked about each text that does not fit any more: ${told.join(' and ')}`,
      )
      await ada.waitForTimeout(700)
      test(
        (await dialog(ada)) === '' && (await word(ada)) === 'Ready',
        'Every question goes when it is answered, and does not come back',
      )
      const now = await seen(ada)
      test(now.D7 === undefined && now.D8 === undefined, 'The refused words are not left on the screen')
      await ready(ada)
      await goTo(ben, 'Assumptions!A1')
      await menu(ben, 'Data', 'Protect')
      await ben.getByRole('button', { name: 'Take it off' }).first().click()
      await ready(ben)
      await ada.waitForTimeout(500)
      await ada.context().setOffline(true)
      await ada.waitForTimeout(500)
      await type(ada, 'Assumptions!D7', 'typed offline')
      await ada.context().setOffline(false)
      await until(
        ada,
        () => valueOf('Assumptions!D7').catch(() => undefined),
        (v) => v === 'typed offline',
        30_000,
      )
      test((await valueOf('Assumptions!D7')) === 'typed offline', 'What fits is saved when the connection is back')
      test(
        (await until(ada, cell('A21'), () => true)) !== undefined ||
          (await valueOf('Model!A21')) === 'while Ada was away',
        'What Ben typed in between is there',
      )
    },
    both,
  )
  await scenario(
    'E03 each one undoes only their own change',
    async () => {
      await type(ada, 'Model!B22', 'ada')
      await ready(ada)
      await type(ben, 'Model!B23', 'ben')
      await ready(ben)
      await ada.waitForTimeout(400)
      await keys(ada, 'Mod+z')
      await ready(ada)
      await ada.waitForTimeout(400)
      test(
        (await valueOf('Model!B22').catch(() => null)) !== 'ada' && (await valueOf('Model!B23')) === 'ben',
        'Undo of Ada leaves the cell of Ben alone',
      )
      await keys(ada, 'Mod+Shift+z')
      await ready(ada)
      test(
        (await until(
          ada,
          () => valueOf('Model!B22'),
          (v) => v === 'ada',
        )) === 'ada',
        'Redo brings it back',
      )
    },
    both,
  )
  await scenario(
    'S16 a whole sheet copied, pasted, sorted and filtered',
    async () => {
      await goTo(ada, 'Model!A3:G11')
      await keys(ada, 'Mod+c')
      await goTo(ada, 'Model!A30')
      await keys(ada, 'Mod+v')
      await ready(ada)
      test((await kept('Model!D31'))[0][0]?.value !== undefined, 'Pasted cells are on the server')
      await keys(ada, 'Mod+z')
      await ready(ada)
      await edit(model, [
        { edit: 'addSheet', name: 'List' },
        {
          edit: 'setCells',
          at: 'List!A1',
          values: [
            ['Name', 'Value'],
            ['b', 2],
            ['a', 3],
            ['c', 1],
          ],
        },
      ])
      await ben.getByRole('tab', { name: 'List' }).click()
      await goTo(ben, 'List!A1:B4')
      await menu(ben, 'Data', 'Sort from small to large')
      if ((await ben.locator('dialog').count()) > 0)
        await ben.locator('dialog').getByRole('button', { name: /^Sort/ }).last().click()
      await ready(ben)
      test(
        JSON.stringify((await kept('List!A2:A4')).map((r) => r[0]?.value)) === '["a","b","c"]',
        `Ben sorted the list: ${(await kept('List!A2:A4')).map((r) => r[0]?.value).join(', ')}`,
      )
    },
    both,
  )
  await scenario(
    'P04 from editor to viewer, while the file is open',
    async () => {
      const editable = () => ben.locator('textarea.ao-sheet-field').evaluate((f) => !f.readOnly),
        before = await editable()
      await gives('viewer')
      const after = await until(ben, editable, (v) => !v, 20_000)
      test(before && !after, 'Ben cannot type any more as soon as he is only a viewer')
      await picture(ben, 'viewer')
      await gives('editor')
      test(await until(ben, editable, (v) => v, 20_000), 'and can again when he may')
    },
    both,
  )
  await scenario(
    'U05 the name at the cell of another person goes, and the frame stays',
    async () => {
      const inked = async () => {
        const { x, y, width, height } = await ada.locator('.ao-grid canvas').boundingBox(),
          shot = (await ada.screenshot({ clip: { x, y, width, height } })).toString('base64')
        return ada.evaluate(async (text) => {
          const [, r, g, b] = /(\d+), (\d+), (\d+)/
              .exec(getComputedStyle(document.querySelector('.ao-here .ao-face')).backgroundColor)
              .map(Number),
            image = await createImageBitmap(
              new Blob([Uint8Array.from(atob(text), (c) => c.charCodeAt(0))], { type: 'image/png' }),
            ),
            pen = new OffscreenCanvas(image.width, image.height).getContext('2d')
          pen.drawImage(image, 0, 0)
          const { data } = pen.getImageData(0, 0, image.width, image.height)
          let n = 0
          for (let i = 0; i < data.length; i += 4)
            if (Math.abs(data[i] - r) + Math.abs(data[i + 1] - g) + Math.abs(data[i + 2] - b) < 12) n++
          return n
        }, shot)
      }
      await goTo(ada, 'Model!A30')
      await goTo(ben, 'Model!C12')
      await until(ada, inked, (n) => n > 60, 10_000)
      const named = await inked()
      await ada.waitForTimeout(3_600)
      const framed = await inked()
      await picture(ada, 'name-gone')
      test(
        framed > 60 && named > framed * 1.15,
        `${named} points in the colour of Ben, and ${framed} after three seconds`,
      )
      await goTo(ben, 'Model!C14')
      test(
        (await until(ada, inked, (n) => n > framed * 1.15, 10_000)) > framed,
        'It is there again when Ben goes to another cell',
      )
    },
    both,
  )
  await scenario(
    'R07 at rest with a live connection',
    async () => {
      const cdp = await ada.context().newCDPSession(ada)
      await cdp.send('Performance.enable')
      await goTo(ada, 'Model!D6')
      await ready(ada)
      await ada.waitForTimeout(1_500)
      let asked = 0
      const paths = [],
        count = (request) => {
          asked++
          paths.push(new URL(request.url()).pathname)
        }
      ada.on('request', count)
      const now = async () =>
          Object.fromEntries((await cdp.send('Performance.getMetrics')).metrics.map((m) => [m.name, m.value])),
        from = await now()
      await ada.waitForTimeout(10_000)
      const to = await now(),
        took = (name) => to[name] - from[name],
        ms = took('ThreadTime') * 100
      ada.off('request', count)
      test(
        ms < 5 && asked <= 2,
        `${ms.toFixed(1)} ms of the processor in a second and ${asked} requests in ten seconds ${paths.join(' ')} (${(took('ScriptDuration') * 100).toFixed(1)} ms in scripts, ${took('LayoutCount')} layouts, ${took('RecalcStyleCount')} times styles)`,
      )
    },
    both,
  )
  await scenario(
    'E02 at the end both have the same file, and so has a page that is opened anew',
    async () => {
      const look = async (page) => {
        const out = []
        for (const sheet of ['Assumptions', 'Model', 'List']) {
          await page.getByRole('tab', { name: sheet }).click()
          await goTo(page, 'A1')
          await ready(page)
          await page.waitForTimeout(300)
          out.push(await seen(page))
        }
        return JSON.stringify(out)
      }
      const a = await look(ada),
        b = await look(ben)
      test(a === b && a.length > 500, 'Both windows show the same cells')
      await ada.goto(url)
      await ready(ada)
      test((await look(ada)) === b, 'and the file opened anew as well')
      const alone = async (page, away) => {
        await away.goto(address)
        await away.waitForTimeout(800)
        await page.goto(url)
        await ready(page)
        await page.getByRole('tab', { name: 'Model' }).click()
        await goTo(page, 'A1')
        await page.mouse.move(700, 5)
        await ready(page)
        await page.waitForTimeout(1_200)
        return page.locator('.ao-grid').screenshot()
      }
      const one = await alone(ada, ben),
        two = await alone(ben, ada)
      test(one.equals(two), 'The pictures of both are equal to the last point')
    },
    both,
  )
  test(
    reported.length === 0,
    reported.length === 0 ? 'The pages reported no error' : reported.slice(0, 3).join(' | ').slice(0, 500),
  )
  const errors = said.split('\n').filter((l) => /error/i.test(l))
  test(
    errors.length === 0,
    errors.length === 0 ? 'The server reported no error' : errors.slice(0, 3).join(' | ').slice(0, 500),
  )
} catch (error) {
  test(false, String(error.stack ?? error).slice(0, 900))
  for (const context of browser?.contexts() ?? [])
    for (const page of context.pages()) {
      console.log(
        `           ${page.url().replace(/key=.*/, '')} ${(await page.locator('body').innerText()).slice(0, 300).replaceAll('\n', ' | ')}`,
      )
      await picture(page, 'stopped')
    }
  console.log(reported.slice(0, 3))
} finally {
  await browser?.close()
  if (server !== undefined && server.exitCode === null) {
    const ended = new Promise((go) => {
      server.once('exit', go)
    })
    server.kill('SIGTERM')
    await ended
  }
  await run('docker', ['stop', '--time', '3', container]).catch(() => undefined)
  await rm(folder, { recursive: true, force: true })
}
console.log(problems === 0 ? 'sheet through the server: no problems' : `sheet through the server: ${problems} problems`)
process.exitCode = problems === 0 ? 0 : 1
