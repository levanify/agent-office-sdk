import { mkdtemp, rm, writeFile } from 'node:fs/promises'
import { createServer } from 'node:net'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { scratchDatabase, startLocalDatabase, startServer } from '@office/server'
import { chromium } from 'playwright-core'
import { builtPage } from '../src/beside-chat/built-pages.ts'
import { makeExampleFiles } from './example-files.mjs'
import { examplePeople } from './example-people.mjs'

const [pictures, only] = process.argv.slice(2),
  appFolder = await builtPage('app'),
  folder = await mkdtemp(join(tmpdir(), 'deck-served-')),
  mod = process.platform === 'darwin' ? 'Meta' : 'Control'
const local = await startLocalDatabase(),
  database = await scratchDatabase(local.owner, local.password, () => undefined)
const port = await new Promise((done) => {
  const probe = createServer()
  probe.listen(0, () => {
    const { port: free } = probe.address()
    probe.close(() => done(free))
  })
})
const address = `http://localhost:${port}`,
  company = examplePeople(address),
  { office } = await startServer({
    people: company.asked,
    database: { owner: database.owner, password: database.password },
    files: join(folder, 'files'),
    address,
    port,
    host: 'localhost',
    server: 'deck-served',
    appFolder,
  })
const browser = await chromium.launch({ channel: 'chrome', headless: true }),
  reported = []
const patience = 90_000
let problems = 0,
  shots = 0
const test = (ok, text) => {
  if (!ok) problems++
  console.log(`  ${ok ? 'passes ' : 'PROBLEM'}  ${text}`)
}
async function windowOf(name, storageState) {
  const context = await browser.newContext({
      viewport: { width: 1440, height: 860 },
      storageState,
      locale: 'en-GB',
      permissions: ['clipboard-read', 'clipboard-write'],
    }),
    page = await context.newPage()
  page.setDefaultTimeout(patience)
  page.on('pageerror', (e) => reported.push(`${name}: ${e.stack ?? e.message}`))
  return page
}
const once = (page, action, input) =>
  page.evaluate(
    async ([name, body]) =>
      (
        await fetch(`/v1/${name}`, {
          method: 'POST',
          headers: { 'content-type': 'application/json' },
          body: JSON.stringify(body),
        })
      ).json(),
    [action, input],
  )
const act = async (page, action, input) => {
  for (let i = 0; ; i++) {
    const reply = await once(page, action, input)
    if (reply.error?.refused !== 'again' || i > 8) return reply
    await page.waitForTimeout(10_000)
  }
}
const picture = async (page, title) => {
  if (pictures !== undefined)
    await page.screenshot({ path: `${pictures}/${String(++shots).padStart(2, '0')}-${title}.png` })
}
const firstDifference = (a, b) => {
  let i = 0
  while (a[i] === b[i]) i++
  return `${a.slice(Math.max(0, i - 60), i + 80)} -> ${b.slice(Math.max(0, i - 60), i + 80)}`
}
const ready = async (page) => {
  await page.locator('.ao-slide-keys').waitFor()
  await page.waitForTimeout(900)
  await page
    .waitForFunction(() => document.querySelector('.ao-status-word')?.textContent === 'Ready', undefined, {
      timeout: patience,
    })
    .catch(() => undefined)
}
const place = async (page, x, y) => {
  const box = await page.locator('.ao-slide-area').boundingBox(),
    scale = Math.min((box.width - 56) / 960, (box.height - 72) / 540)
  return [box.x + (box.width - 960 * scale) / 2 + x * scale, box.y + (box.height - 540 * scale) / 2 + y * scale]
}
const still = async (page) => {
  const close = page.getByRole('button', { name: 'Close', exact: true })
  if ((await close.count()) > 0) await close.first().click()
  await page.locator('.ao-slide-keys').focus()
  for (let i = 0; i < 3; i++) await page.keyboard.press('Escape')
  await page.evaluate(() => document.activeElement?.blur())
  await page.mouse.move(700, 5)
  for (const said of await page.getByRole('button', { name: 'Close this message' }).all()) await said.click()
}
const drawn = async (page) => {
  await page.waitForTimeout(900)
  const box = await page.locator('.ao-slide-area').boundingBox()
  return page.screenshot({ clip: box })
}
async function scenario(name, go) {
  if (only !== undefined && !only.split(',').some((o) => name.includes(o))) return
  console.log(name)
  try {
    await go()
  } catch (error) {
    test(false, String(error).slice(0, 500))
  }
  for (const c of browser.contexts())
    for (const p of c.pages()) for (let i = 0; i < 3; i++) await p.keyboard.press('Escape')
}
try {
  const one = await windowOf('one')
  await company.signsIn(one.context(), company.joins('Ada', 'admin'))
  await one.goto(address)
  await one.getByText('My files').first().waitFor()
  const { deck, model, edit, good } = await makeExampleFiles((name, input) => act(one, name, input)),
    url = (await act(one, 'open', { id: deck })).url,
    two = await windowOf('two', await one.context().storageState())
  await edit(deck, [
    {
      edit: 'addTable',
      slide: 'Slide 3',
      position: { x: 60, y: 140, width: 560 },
      content: [
        ['In millions of euros', 'Today'],
        ['Value of the company', ''],
        ['Net debt', ''],
      ],
      headingRow: true,
    },
  ]).catch((error) => {
    console.log(`  the table was there: ${error.message.slice(0, 80)}`)
  })
  const words = async () => JSON.stringify(await good('fetch', { id: deck, what: 'content' }))
  await one.goto(url)
  await two.goto(url)
  await ready(one)
  await ready(two)
  await picture(one, 'opened')
  const same = async (what) => {
    await ready(one)
    await ready(two)
    await still(one)
    await still(two)
    const a = await drawn(one),
      b = await drawn(two)
    if (pictures !== undefined && !a.equals(b)) {
      await writeFile(`${pictures}/differs-${shots}-0.png`, a)
      await writeFile(`${pictures}/differs-${shots}-1.png`, b)
    }
    test(a.equals(b), `${what}: both windows draw the same slide`)
    await one.reload()
    await ready(one)
    const n = await two.locator('.ao-slide-count').textContent()
    while ((await one.locator('.ao-slide-count').textContent()) !== n) {
      await one.locator('.ao-slide-keys').focus()
      await one.keyboard.press('PageDown')
      await one.waitForTimeout(60)
    }
    await still(one)
    const anew = await drawn(one)
    if (pictures !== undefined && !anew.equals(a)) {
      await writeFile(`${pictures}/anew-${shots}-0.png`, a)
      await writeFile(`${pictures}/anew-${shots}-1.png`, anew)
    }
    test(anew.equals(a), 'and so does the file opened again from the server')
  }
  await scenario('R01 slide image exports', async () => {
    await one.locator('.ao-slide-keys').focus()
    await one.keyboard.press('Home')
    const download = async (name) => {
      await one.getByRole('button', { name: 'Download', exact: true }).click()
      const choice = one.getByRole('menuitem', { name, exact: true })
      await choice.waitFor({ timeout: 5000 })
      const exported = one.waitForEvent('download', { timeout: 18000 })
      const warning = one.getByRole('button', { name: 'Download it anyway' })
      await choice.click()
      if (await Promise.race([exported.then(() => false), warning.waitFor({ timeout: 20000 }).then(() => true)]))
        await warning.click()
      const saved = await exported
      const source = await saved.createReadStream(),
        bytes = []
      for await (const chunk of source) bytes.push(chunk)
      return { name: saved.suggestedFilename(), data: Buffer.concat(bytes) }
    }
    for (const [format, width] of [
      ['JPEG', 960],
      ['PNG', 1920],
    ]) {
      const saved = await download('This slide as ' + format + ' · ' + width + ' px')
      const size = await one.evaluate(async (text) => {
        const raw = Uint8Array.from(atob(text), (v) => v.charCodeAt(0)),
          image = await createImageBitmap(new Blob([raw]))
        return [image.width, image.height]
      }, saved.data.toString('base64'))
      test(
        saved.name.endsWith('.' + format.toLowerCase()) && size[0] === width && size[1] > 0,
        format + ' actual pixels ' + size.join(' by '),
      )
    }
    for (const name of ['Handouts · 4 per page', 'Speaker notes', 'Visible slides as JPEG · ZIP']) {
      const saved = await download(name),
        zipped = name.endsWith('ZIP')
      test(
        saved.name.endsWith(zipped ? '.zip' : '.pdf') &&
          saved.data.subarray(0, 2).toString() === (zipped ? 'PK' : '%P'),
        name,
      )
    }
  })
  await scenario('D12 consented remote show', async () => {
    const current = () => act(two, 'fetch', { id: deck, what: 'presentation' })
    const button = (name) => one.getByRole('button', { name, exact: true }).click()
    const pressed = one.context().waitForEvent('page', { timeout: 12_000 })
    await button('Presenter view')
    const audience = await pressed
    await audience.getByLabel('Slide 1', { exact: true }).waitFor()
    test((await current()).error?.refused === 'not_allowed', 'a local show does not grant control')
    const opening = one.waitForResponse((r) => r.url().endsWith('/v1/session'))
    await button('Allow my agents to control this show')
    test((await opening).ok(), 'the signed-in presenter granted control')
    const before = await current(),
      { session, sequence, screen } = before.presentation
    const input = {
      id: deck,
      command: { action: 'send', session, sequence, control: { action: 'next' } },
      changeId: before.generation + '-advance-once',
    }
    const sent = await act(two, 'session', input),
      again = await act(two, 'session', input)
    test(sent.status === 'waiting' && again.sequence === sent.sequence, 'the service queued one command')
    await audience.getByLabel('Slide 2', { exact: true }).waitFor({ timeout: 12_000 })
    for (let i = 0; i < 20 && (await current()).presentation?.status === 'waiting'; i++) await two.waitForTimeout(100)
    const received = await current()
    test(
      received.presentation.screen.slide === screen.next && received.presentation.status === 'active',
      'the presenter confirmed the observed slide',
    )
    const laser = { action: 'laser', x: 0.5, y: 0.5, ttl: 2200 }
    const pointer = await act(two, 'session', {
      id: deck,
      command: { action: 'send', session, sequence: received.presentation.sequence, control: laser },
      changeId: before.generation + '-laser',
    })
    test(pointer.status === 'waiting', 'the remote pointer is queued')
    await audience.locator('svg circle').waitFor({ state: 'visible', timeout: 8_000 })
    test(
      (await audience.locator('svg circle').getAttribute('cy')) === '500',
      'the pointer is visible halfway down the slide',
    )
    await audience.locator('svg circle').waitFor({ state: 'hidden', timeout: 5_000 })
    const closing = one.waitForResponse((r) => r.url().endsWith('/v1/session'))
    await button('Stop agent control')
    await closing
    test((await current()).error?.refused === 'not_allowed', 'withdrawal reaches the other client')
    await button('End show')
    test((await good('fetch', { id: deck })).revision === before.revision, 'the presentation leaves file history alone')
    await one.locator('.ao-slide-keys').focus()
    await one.keyboard.press('Home')
  })
  await scenario('E03 two windows on one deck', async () => {
    for (const p of [one, two]) {
      await p.locator('.ao-slide-keys').focus()
      await p.keyboard.press('PageDown')
    }
    const [x, y] = await place(one, 200, 74),
      [toX, toY] = await place(one, 320, 150)
    await one.mouse.move(x, y)
    await one.mouse.down()
    await one.mouse.move(toX, toY, { steps: 8 })
    await two.getByRole('button', { name: 'Text box' }).click()
    await two.mouse.click(...(await place(two, 60, 500)))
    await two.keyboard.type('Typed in the second window')
    await two.waitForTimeout(500)
    await picture(one, 'two-at-once')
    await one.mouse.up()
    await ready(two)
    await ready(one)
    test((await words()).includes('Typed in the second window'), 'the text of the second window is on the server')
    await same('after a drag and typing at the same moment')
  })
  await scenario('T06 typing, undo and another tab', async () => {
    const textOf = async () => JSON.stringify(await good('fetch', { id: deck, what: 'content', place: 'Slide 1' })),
      tabs = one.locator('.ao-open-name'),
      name = await tabs.first().getAttribute('title'),
      tree = async (says) => {
        if ((await one.getByText(says, { exact: true }).count()) === 0) return
        await one.getByText(says, { exact: true }).first().click()
        await one.waitForTimeout(900)
      }
    await tree('My files')
    await tree('Project Halden')
    await picture(one, 'files')
    await one.getByText('Halden Foods model', { exact: true }).first().click()
    await one.locator('.ao-sheet').waitFor()
    await tabs.filter({ hasText: name }).first().click()
    await ready(one)
    await one.locator('.ao-slide-keys').focus()
    await one.keyboard.press('Home')
    await one.keyboard.press('Tab')
    await one.keyboard.press('F2')
    await one.keyboard.press('End')
    await one.keyboard.type(' kept')
    await one.waitForTimeout(1_500)
    test((await textOf()).includes(' kept'), 'the words are saved while the caret stays')
    await one.keyboard.press(`${mod}+z`)
    await one.waitForTimeout(1_500)
    await picture(one, 'undo-in-text')
    test(
      !(await textOf()).includes(' kept') && (await one.getByText(/could not undo/i).count()) === 0,
      'undo works without leaving the text',
    )
    test((await one.locator('.ao-caret').count()) === 1, 'and the caret stays')
    if ((await tabs.count()) > 1) {
      await one.locator('.ao-slide-writing textarea').focus()
      await one.keyboard.type(' before')
      await tabs.filter({ hasNotText: name }).first().click()
      await one.locator('.ao-sheet').waitFor()
      await tabs.filter({ hasText: name }).first().click()
      await one.locator('.ao-slide-area').waitFor({ state: 'visible' })
      await one.waitForTimeout(300)
      test((await textOf()).includes(' before'), 'what was typed just before changing the tab is saved')
      await one.mouse.move(700, 5)
      if ((await one.locator('.ao-slide-writing textarea').count()) > 0)
        await one.locator('.ao-slide-writing textarea').focus()
      else {
        await one.locator('.ao-slide-keys').focus()
        await one.keyboard.press('F2')
      }
      await one.keyboard.press('End')
      await one.keyboard.type(' after')
      await one.waitForTimeout(1_500)
      await picture(one, 'back-in-tab')
      test((await textOf()).includes(' before after'), 'and what is typed after coming back')
    } else test(false, 'there are no two tabs to change between')
    await two.locator('.ao-slide-keys').focus()
    await two.keyboard.press('Home')
    await same('after typing in two tabs')
  })
  await scenario('E04 speaker notes in two windows', async () => {
    const notesOf = async () => JSON.stringify(await good('fetch', { id: deck, what: 'content', place: 'Slide 1' })),
      box = (page) => page.getByLabel('Notes for the speaker')
    for (const p of [one, two]) {
      await p.locator('.ao-slide-keys').focus()
      await p.keyboard.press('Home')
    }
    await box(one).click()
    await one.keyboard.press(`${mod}+a`)
    await one.keyboard.type('Words of the first window')
    await one.waitForTimeout(250)
    await box(two).click()
    await two.keyboard.type('zz')
    await two.waitForTimeout(200)
    await picture(two, 'notes-held')
    test((await two.getByText(/is typing here/).count()) > 0, 'the second window says that somebody is typing there')
    if ((await two.locator('dialog[open]').count()) > 0)
      await two.getByRole('button', { name: 'Close', exact: true }).last().click()
    await ready(one)
    await ready(two)
    test(
      (await notesOf()).includes('Words of the first window') && !(await notesOf()).includes('zz'),
      'the words of the first are kept',
    )
    await two.context().setOffline(true)
    await box(two).click()
    await two.keyboard.press(`${mod}+a`)
    await two.keyboard.type('Written offline')
    await two.waitForTimeout(1_000)
    await box(one).click()
    await one.keyboard.press(`${mod}+a`)
    await one.keyboard.type('Written meanwhile')
    await ready(one)
    await two.context().setOffline(false)
    await two.locator('.ao-kept-text').waitFor({ timeout: 20_000 })
    await picture(two, 'notes-refused')
    test(
      (await two.locator('.ao-kept-text').textContent()).includes('offline') &&
        (await notesOf()).includes('Written meanwhile'),
      'notes written offline do not overwrite newer ones, and the page gives the words back',
    )
    await two.getByRole('button', { name: 'Close', exact: true }).last().click()
    await same('after notes of two windows')
  })
  await scenario('D12 a picture is put in, cropped and replaced', async () => {
    const bytes = await one.screenshot({ clip: { x: 0, y: 0, width: 320, height: 180 } }),
      file = { name: 'shot.png', mimeType: 'image/png', buffer: bytes }
    await one.getByRole('button', { name: 'Picture', exact: true }).first().click()
    await one.locator('input[type=file]').first().setInputFiles(file)
    await ready(one)
    await one.waitForTimeout(600)
    await picture(one, 'picture')
    test(
      (await one.evaluate(() => document.activeElement?.className ?? '')) === 'ao-slide-keys',
      'the keys are with the slide again',
    )
    await one.keyboard.press(`${mod}+1`)
    await one.getByRole('button', { name: 'Crop', exact: true }).click()
    await picture(one, 'crop')
    await one.keyboard.press('Enter')
    const left = one.getByRole('textbox', { name: 'Off the left %' })
    await left.fill('25')
    await left.press('Enter')
    await ready(one)
    await picture(one, 'cropped')
    await same('a picture with a crop')
    await one.locator('.ao-slide-keys').focus()
    await one.mouse.click(...(await place(one, 440, 260)))
    await one.keyboard.press(`${mod}+1`)
    await one.getByRole('button', { name: 'Replace', exact: true }).click()
    await one
      .locator('input[type=file]')
      .first()
      .setInputFiles({ ...file, buffer: await one.screenshot({ clip: { x: 400, y: 0, width: 320, height: 180 } }) })
    await ready(one)
    await picture(one, 'replaced')
    await one.locator('.ao-slide-keys').focus()
    await one.keyboard.press('Escape')
    await one
      .locator('.ao-choose-file input')
      .first()
      .setInputFiles({ ...file, buffer: await one.screenshot({ clip: { x: 0, y: 400, width: 320, height: 180 } }) })
    await ready(one)
    await picture(one, 'background')
    await same('a replaced picture and a picture as background')
  })
  await scenario('L09 a number from a spreadsheet', async () => {
    for (const p of [one, two]) {
      await p.locator('.ao-slide-keys').focus()
      await p.keyboard.press('End')
    }
    await one.mouse.dblclick(...(await place(one, 560, 180)))
    await one.keyboard.press('Escape')
    await one.getByRole('button', { name: 'Links, sources and checks' }).click()
    await one.getByRole('menuitem', { name: /spreadsheet/ }).click()
    await one.getByRole('textbox', { name: 'Find a spreadsheet' }).fill('Halden')
    await one.getByRole('button', { name: 'Find', exact: true }).click()
    await one.getByRole('combobox', { name: 'Spreadsheet' }).waitFor()
    await one.getByRole('textbox', { name: /Cell for a number/ }).fill('Model!C4')
    await picture(one, 'link-dialog')
    await one.getByRole('button', { name: 'Link', exact: true }).click()
    await ready(one)
    await picture(one, 'linked')
    test((await words()).includes('412.5'), 'the number is in the deck')
    await edit(model, [{ edit: 'setCells', at: 'Assumptions!B5', values: [[500]] }])
    await one.waitForTimeout(19_000)
    await picture(one, 'link-old')
    const changed = one.getByRole('button', { name: /linked number/ })
    test((await changed.count()) === 1, 'the page says that the number has changed')
    if ((await changed.count()) === 1) {
      await changed.click()
      await picture(one, 'links-panel')
      await one
        .getByRole('button', { name: /^Update/ })
        .first()
        .click()
      await ready(one)
      test((await words()).includes('500'), 'the new number comes after Update')
    }
    await same('a linked number')
  })
  await scenario('D04 paste a Mekko', async () => {
    await edit(deck, [{ edit: 'addSlide', layout: 'Blank', where: 'end' }])
    const slides = (await good('fetch', { id: deck, what: 'outline' })).outline.filter((o) =>
      /^Slide \d+$/.test(o.place),
    ).length
    await ready(one)
    await one.locator('.ao-slide-keys').focus()
    await one.keyboard.press('End')
    await one.getByRole('button', { name: 'Chart', exact: true }).click({ timeout: 8000 })
    await one.getByRole('combobox', { name: 'Kind', exact: true }).selectOption('mekko')
    const data = one.getByRole('textbox', { name: 'Chart data' }),
      add = one.getByRole('button', { name: 'Add', exact: true })
    await data.fill('City\tWidth\tPrice\nParis\t2\t5\nTokyo\t3')
    test(await add.isDisabled(), 'missing height prevents insertion')
    await data.fill('City\tWidth\tPrice\nParis\t2\t5\nTokyo\t3\t10')
    await add.click({ timeout: 5000 })
    await ready(one)
    await picture(one, 'mekko')
    const text = JSON.stringify(await good('fetch', { id: deck, what: 'content', place: `Slide ${slides}` }))
    test(
      text.includes('Weighted mean · 8') && text.includes('Paris · 2'),
      'the chart on the slide uses the pasted values',
    )
  })
  await scenario('H03 bubble roles', async () => {
    await edit(model, [
      {
        edit: 'setCells',
        at: 'Model!N1',
        values: [
          ['Market', 'Time', 'Price', 'Size', 'ID'],
          ['East', 12, 6, 90, 'E-1'],
          ['West', 15, 8, 70, 'W-2'],
          ['South', 17, 4, 30, 'S-3'],
        ],
      },
    ])
    await edit(deck, [{ edit: 'addSlide', layout: 'Blank', where: 'end' }])
    const slides = (await good('fetch', { id: deck, what: 'outline' })).outline.filter((o) =>
      /^Slide \d+$/.test(o.place),
    ).length
    await edit(deck, [
      {
        edit: 'addChart',
        on: `Slide ${slides}`,
        kind: 'bubble',
        name: 'Market',
        position: { x: 100, y: 100, width: 650, height: 300 },
        data: { points: [{ name: 'Market', x: [1, 2], y: [2, 1], size: [5, 6] }] },
      },
    ])
    await one.locator('.ao-slide-keys').focus()
    await one.keyboard.press('End')
    await ready(one)
    await one.mouse.click(...(await place(one, 240, 190)))
    await one.getByRole('button', { name: 'Links, sources and checks' }).click()
    await one.getByRole('menuitem', { name: /spreadsheet/ }).click()
    await one.getByRole('textbox', { name: 'Find a spreadsheet' }).fill('Halden')
    await one.getByRole('button', { name: 'Find', exact: true }).click()
    await one.getByRole('combobox', { name: 'Spreadsheet' }).waitFor()
    await picture(one, 'before-point-roles')
    for (const [name, range] of [
      ['X values', 'Model!O2:O4'],
      ['Y values', 'Model!P2:P4'],
      ['Bubble sizes', 'Model!Q2:Q4'],
      ['Point labels', 'Model!N2:N4'],
      ['Point IDs', 'Model!R2:R4'],
    ])
      await one.getByLabel(name, { exact: true }).fill(range, { timeout: 5000 })
    await one.getByRole('button', { name: 'Preview points' }).click()
    await one.getByText('East', { exact: true }).waitFor({ timeout: 5000 })
    await one.getByText('E-1', { exact: true }).waitFor({ timeout: 5000 })
    await picture(one, 'point-roles')
    await one.getByRole('button', { name: 'Link', exact: true }).click()
    await ready(one)
    const contents = JSON.stringify(await good('fetch', { id: deck, what: 'content', place: `Slide ${slides}` }))
    test(
      contents.includes('90') && contents.includes('70') && contents.includes('East'),
      'bubble values and labels reached the deck',
    )
  })
  await scenario('H03 a chart with numbers from a spreadsheet', async () => {
    await edit(deck, [{ edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'Revenue by year' }])
    const slides = (await good('fetch', { id: deck, what: 'outline' })).outline.filter((o) =>
      /^Slide \d+$/.test(o.place),
    ).length
    await edit(deck, [
      {
        edit: 'addChart',
        on: `Slide ${slides}`,
        kind: 'column',
        name: 'Revenue',
        data: { artifact: model, range: 'Model!A3:D4', seriesIn: 'rows' },
      },
    ])
    for (const p of [one, two]) {
      await p.locator('.ao-slide-keys').focus()
      await p.keyboard.press('End')
    }
    await ready(one)
    await picture(one, 'chart')
    const before = await drawn(one)
    await edit(model, [{ edit: 'setCells', at: 'Assumptions!B5', values: [[900]] }])
    const changed = one.getByRole('button', { name: /linked numbers? ha/ })
    await changed.waitFor({ timeout: 25_000 })
    await changed.click()
    await one
      .getByRole('button', { name: /^Update (one|\d+) number/ })
      .first()
      .click()
    await ready(one)
    await one.waitForTimeout(600)
    await picture(one, 'chart-updated')
    test((await changed.count()) === 0, 'after Update nothing is old any more')
    test(
      JSON.stringify(await good('fetch', { id: deck, what: 'content', place: `Slide ${slides}` })).includes('900'),
      'the chart on the server has the new number',
    )
    test(!before.equals(await drawn(one)), 'the picture has changed')
    await same('a chart')
    for (const p of [one, two]) {
      await p.locator('.ao-slide-keys').focus()
      await p.keyboard.press('PageUp')
    }
  })
  await scenario('L01 cells of a spreadsheet pasted on a slide', async () => {
    await edit(deck, [{ edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'Pasted from the model' }])
    const last = (await good('fetch', { id: deck, what: 'outline' })).outline.filter((o) =>
        /^Slide \d+$/.test(o.place),
      ).length,
      here = () => good('fetch', { id: deck, what: 'trace', place: `Slide ${last}` }).then((r) => r.sources),
      said = async () => {
        const {
          notCurrent: _changed,
          notes: _notes,
          request: _request,
          seen: _seen,
          ...slide
        } = await good('fetch', { id: deck, what: 'content', place: `Slide ${last}` })
        return JSON.stringify(slide)
      },
      linked = async () => (await here()).filter((s) => s.id === model).length,
      becomes = async (count) => {
        for (const until = Date.now() + patience; (await linked()) !== count && Date.now() < until;)
          await one.waitForTimeout(500)
        return (await linked()) === count
      }
    const tabs = one.locator('.ao-open-name'),
      deckName = await tabs.first().getAttribute('title'),
      inTree = (says) => one.getByText(says, { exact: true }).first(),
      unfold = async (folder, inside) => {
        for (let i = 0; i < 6 && !(await inTree(inside).isVisible()); i++) {
          await inTree(folder).click()
          await inTree(inside)
            .waitFor({ timeout: 20_000 })
            .catch(() => undefined)
        }
      }
    const toModel = async (cells) => {
      if ((await tabs.filter({ hasText: 'Halden Foods model' }).count()) === 0) {
        await unfold('My files', 'Project Halden')
        await unfold('Project Halden', 'Halden Foods model')
        await inTree('Halden Foods model').click()
      } else await tabs.filter({ hasText: 'Halden Foods model' }).first().click()
      await one.locator('.ao-sheet').waitFor()
      await one.waitForTimeout(600)
      const box = one.getByLabel('Go to a cell or a name')
      await box.fill(cells)
      await box.press('Enter')
      await one.keyboard.press(`${mod}+c`)
      await one.waitForTimeout(200)
    }
    const toDeck = async () => {
        await tabs.filter({ hasText: deckName }).first().click()
        await ready(one)
        await one.locator('.ao-slide-keys').focus()
        await one.keyboard.press('End')
      },
      way = async (name) => {
        await one.getByRole('button', { name: 'Ways to paste' }).click()
        await picture(one, `way-${name}`)
        await one.getByRole('menuitem', { name }).or(one.getByRole('menuitemcheckbox', { name })).click()
        await ready(one)
        await one.waitForTimeout(500)
      }
    await two.locator('.ao-slide-keys').focus()
    await two.keyboard.press('End')
    await toModel('Model!A3:E7')
    await toDeck()
    await one.keyboard.press(`${mod}+v`)
    await ready(one)
    await one.waitForTimeout(500)
    await picture(one, 'cells-pasted')
    test((await linked()) === 19, `every filled cell is linked (${await linked()})`)
    const old = one.getByRole('button', { name: /linked numbers? ha/ }),
      pasted = await said()
    await edit(model, [{ edit: 'setCells', at: 'Assumptions!B5', values: [[1000]] }])
    await old.waitFor({ timeout: patience })
    const still = await said()
    test(
      still === pasted && !pasted.includes('1,000.0'),
      `nothing changes on the slide by itself${still === pasted ? '' : `: ${firstDifference(pasted, still)}`}`,
    )
    await old.click()
    await one
      .getByRole('button', { name: /^Update (one|\d+) number/ })
      .first()
      .click()
    await ready(one)
    await one.waitForTimeout(600)
    await picture(one, 'cells-updated')
    const now = await said()
    test(
      ['1,000.0', '1,068.0', '385.0', '159.0'].every((n) => now.includes(n)) && !now.includes('412.5'),
      'after Update the slide shows the new numbers',
    )
    test((await old.count()) === 0, 'and nothing is old any more')
    await same('a linked table')
    await edit(model, [{ edit: 'setCells', at: 'Model!A6', values: [['Costs of running']] }])
    await old.waitFor({ timeout: patience })
    await old.click()
    await one
      .getByRole('button', { name: /^Update (one|\d+) number/ })
      .first()
      .click()
    await ready(one)
    await one.waitForTimeout(600)
    await picture(one, 'name-updated')
    test((await said()).includes('Costs of running'), 'a name in the table follows too')
    await toDeck()
    await one.keyboard.press('Tab')
    await one.keyboard.press('Tab')
    await one.keyboard.press('Delete')
    await ready(one)
    await one.keyboard.press(`${mod}+v`)
    await ready(one)
    await one.waitForTimeout(500)
    test(await becomes(19), 'pasted once more')
    await way('Plain table')
    await picture(one, 'plain')
    test((await becomes(0)) && (await said()).includes('1,000.0'), 'a plain table has the same numbers and no link')
    await one.keyboard.press(`${mod}+z`)
    await ready(one)
    await one.waitForTimeout(400)
    test(await becomes(19), 'undo goes back to the linked table')
    await one.keyboard.press(`${mod}+z`)
    await ready(one)
    await one.keyboard.press(`${mod}+v`)
    await ready(one)
    await one.waitForTimeout(500)
    await way('Picture')
    test(
      (await becomes(0)) && !(await said()).includes('1,000.0') && (await said()).includes('Model!A3:E7'),
      'a picture of the cells',
    )
    await picture(one, 'cells-picture')
    await same('a picture of cells')
    await toModel('Model!C18')
    await toDeck()
    await one.keyboard.press(`${mod}+v`)
    await ready(one)
    await one.waitForTimeout(500)
    await picture(one, 'one-cell')
    test(await becomes(1), 'one cell is one linked number')
    await toModel('Model!A16:C18')
    await edit(model, [{ edit: 'setCells', at: 'Model!C17', values: [['=1/0']] }])
    await toDeck()
    await one.keyboard.press(`${mod}+v`)
    await ready(one)
    await one.waitForTimeout(900)
    await picture(one, 'not-linked')
    test(
      (await one.getByText(/without links/).count()) === 1 &&
        (await linked()) === 1 &&
        (await said()).includes('Net debt'),
      'cells that cannot be linked any more come as plain text, and the page says so',
    )
  })
  await scenario('L09 a linked number when the live line comes late', async () => {
    const late = await windowOf('late', await one.context().storageState()),
      states = late.locator('.ao-panel .ao-said')
    let letGo = () => undefined
    const held = new Promise((go) => {
      letGo = go
    })
    await late.routeWebSocket(/\/live/, async (ws) => {
      await held
      ws.connectToServer()
    })
    await late.goto(url)
    await late.locator('.ao-slide-keys').waitFor()
    await late.getByRole('button', { name: 'Links, sources and checks' }).click()
    await late.getByRole('menuitem', { name: 'Links', exact: true }).click()
    await states.first().waitFor()
    test(
      (await states.allTextContents()).every((s) => s === 'Not checked yet'),
      'before the line is there no link says that it is up to date',
    )
    letGo()
    const began = Date.now()
    test(
      await states
        .filter({ hasNotText: 'Not checked yet' })
        .first()
        .waitFor({ timeout: 6_000 })
        .then(
          () => true,
          () => false,
        ),
      `they are checked once the line is there (after ${Date.now() - began} ms)`,
    )
    await picture(late, 'late-line')
    await late.context().close()
  })
  await scenario('E05 offline and back', async () => {
    await one.context().setOffline(true)
    await one.waitForTimeout(400)
    await one.locator('.ao-slide-keys').focus()
    await one.keyboard.press('Tab')
    await one.keyboard.press('ArrowDown')
    await one.keyboard.press('ArrowDown')
    await one.waitForTimeout(11_000)
    await picture(one, 'offline')
    test((await one.getByText(/Offline\./).count()) > 0, 'the page says that it is offline')
    await one.context().setOffline(false)
    await one.waitForTimeout(6_000)
    await ready(one)
    await same('after coming back')
  })
  await scenario('D12 shapes go from one deck to another', async () => {
    await one.locator('.ao-slide-keys').focus()
    for (const key of ['Home', 'PageDown', 'PageDown', 'Tab']) await one.keyboard.press(key)
    await one.keyboard.press(`${mod}+c`)
    await one.waitForTimeout(200)
    const other = (await good('create', { type: 'deck', title: 'Another deck', changeId: 'g1-other-1' })).id
    await one.goto((await act(one, 'open', { id: other })).url)
    await ready(one)
    test((await one.getByText('no slides yet').count()) > 0, 'an empty deck says so')
    await one.getByRole('button', { name: /first slide/ }).click()
    await ready(one)
    await one.locator('.ao-slide-keys').focus()
    await one.keyboard.press(`${mod}+v`)
    await one.waitForTimeout(1_500)
    await ready(one)
    await picture(one, 'from-another-deck')
    test((await one.getByText('A change was not saved').count()) === 0, 'nothing was refused')
    test(
      JSON.stringify(await good('fetch', { id: other, what: 'content' })).includes('What the company is worth'),
      'the shape is in the other deck',
    )
  })
  test(
    reported.length === 0,
    reported.length === 0 ? 'the pages reported no error' : reported.slice(0, 3).join(' | ').slice(0, 500),
  )
} finally {
  await browser.close()
  await office.close()
  await database.drop()
  await rm(folder, { recursive: true, force: true })
}
console.log(problems === 0 ? 'deck through the server: no problems' : `deck through the server: ${problems} problems`)
process.exitCode = problems === 0 ? 0 : 1
