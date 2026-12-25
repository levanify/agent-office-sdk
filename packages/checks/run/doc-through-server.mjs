import { mkdtemp, rm, writeFile } from 'node:fs/promises'
import { createServer } from 'node:net'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { scratchDatabase, startLocalDatabase, startServer } from '@office/server'
import { chromium } from 'playwright-core'
import { builtPage } from '../src/beside-chat/built-pages.ts'
import { examplePeople } from './example-people.mjs'

const [pictures, only] = process.argv.slice(2),
  appFolder = await builtPage('app'),
  folder = await mkdtemp(join(tmpdir(), 'doc-served-')),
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
    server: 'doc-served',
    appFolder,
  })
const browser = await chromium.launch({ channel: 'chrome', headless: true }),
  reported = []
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
  page.setDefaultTimeout(8_000)
  page.on('pageerror', (e) => reported.push(`${name}: ${e.message}`))
  return page
}
const act = (page, action, input) =>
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
const cards = (page) => page.locator('.ao-panel .ao-thread .ao-link-words').allTextContents()
const picture = async (page, title) => {
  if (pictures !== undefined)
    await page.screenshot({ path: `${pictures}/served-${String(++shots).padStart(2, '0')}-${title}.png` })
}
const frames = (page) =>
  page.evaluate(async () => {
    for (let i = 0; i < 3; i++) await new Promise((go) => requestAnimationFrame(go))
  })
const ready = async (page) => {
  await page.locator('.ao-writing-field').waitFor({ state: 'attached' })
  await page.waitForTimeout(700)
  await page
    .waitForFunction(() => document.querySelector('.ao-status-word')?.textContent === 'Ready', undefined, {
      timeout: 8_000,
    })
    .catch(() => undefined)
  await frames(page)
}
const keys = (page) => page.locator('.ao-writing-field').focus()
const start = async (page) => {
  await keys(page)
  await page.keyboard.press(mod === 'Meta' ? 'Meta+ArrowUp' : 'Control+Home')
  await frames(page)
}
const item = async (page, menu, name) => {
  await page.getByRole('button', { name: menu, exact: true }).first().click()
  await page.getByRole('menuitem', { name }).locator('visible=true').first().click()
  await frames(page)
}
const drawn = async (page) => {
  const close = page.locator('.ao-panel').getByRole('button', { name: 'Close', exact: true })
  if ((await close.count()) > 0) await close.first().click()
  await start(page)
  await page.mouse.move(700, 5)
  const scroll = (y) =>
      page.evaluate((to) => {
        document.querySelector('.ao-doc-scroll').scrollTop = to
      }, y),
    out = []
  await page.evaluate(() => document.activeElement?.blur())
  await page
    .locator('.ao-other-caret')
    .first()
    .waitFor({ state: 'detached', timeout: 100 })
    .catch(() => undefined)
  await page.addStyleTag({ content: '.ao-other-caret { visibility: hidden }' })
  for (const y of [0, 620]) {
    await scroll(y + 90)
    await frames(page)
    await scroll(y)
    await page.waitForTimeout(300)
    await frames(page)
    out.push(await page.locator('.ao-doc-desk').screenshot())
  }
  await scroll(0)
  return out
}
async function scenario(name, go) {
  if (only !== undefined && !name.includes(only)) return
  console.log(name)
  try {
    await go()
  } catch (error) {
    test(false, String(error).slice(0, 500))
  }
}
try {
  const one = await windowOf('one')
  await company.signsIn(one.context(), company.joins('Ada', 'admin'))
  await one.goto(address)
  await one.getByText('My files').first().waitFor()
  let turn = 0
  const good = async (name, input) => {
    const reply = await act(one, name, input)
    if (reply.seen === undefined) throw new Error(`${name} was refused: ${JSON.stringify(reply)}`)
    return reply
  }
  const edit = async (file, edits) => {
    const seen = await good('fetch', { id: file, what: 'outline' })
    return good('edit', {
      id: file,
      changeId: `g1-notes-edit-${turn++}`,
      baseRevision: seen.revision,
      request: seen.request,
      seen: [seen.seen],
      edits,
    })
  }
  const model = (await good('create', { type: 'spreadsheet', title: 'Halden Foods model', changeId: 'g1-model-1' })).id
  await edit(model, [
    { edit: 'renameSheet', sheet: 'Sheet1', name: 'Assumptions' },
    { edit: 'addSheet', name: 'Model' },
    { edit: 'setCells', at: 'Assumptions!A5', values: [['Revenue 2024', 412.5]] },
    {
      edit: 'setCells',
      at: 'Model!A3',
      values: [
        ['', 2024, 2025, 2026],
        ['Revenue', '=Assumptions!B5', '=B4*1.1', '=C4*1.1'],
      ],
    },
  ])
  const id = (await good('create', { type: 'document', title: 'Notes for the board', changeId: 'g1-notes-1' })).id
  await edit(id, [
    {
      edit: 'insertBlocks',
      where: 'start',
      blocks: [
        { paragraph: 'Plan for the year', named: 'Heading 1' },
        { paragraph: 'Revenue grows by a tenth.' },
        { paragraph: 'Costs stay where they are.' },
        {
          table: {
            content: [
              ['Item', '2026'],
              ['Retail', '48.2'],
            ],
            headingRows: 1,
          },
        },
        { paragraph: 'The end.' },
      ],
    },
  ])
  const url = (await act(one, 'open', { id })).url,
    two = await windowOf('two', await one.context().storageState()),
    words = async () => JSON.stringify(await good('fetch', { id, what: 'content' }))
  await one.goto(url)
  await two.goto(url)
  await ready(one)
  await ready(two)
  await picture(one, 'opened')
  const same = async (what) => {
    await ready(one)
    await ready(two)
    const a = await drawn(one),
      b = await drawn(two),
      equal = a.every((s, i) => s.equals(b[i]))
    test(equal, `${what}: both windows draw the same pages`)
    if (!equal && pictures !== undefined)
      for (const [i, s] of [...a, ...b].entries()) await writeFile(`${pictures}/served-differ-${i}.png`, s)
    await one.reload()
    await ready(one)
    const c = await drawn(one),
      anew = c.every((s, i) => s.equals(b[i]))
    test(anew, `${what}: and so does the page opened anew from the server`)
    if (!anew && pictures !== undefined)
      for (const [i, s] of [...b, ...c].entries())
        await writeFile(`${pictures}/served-anew-${what.replaceAll(' ', '-')}-${i}.png`, s)
  }
  await scenario('E03 two windows on one document', async () => {
    await start(one)
    await one.keyboard.press('ArrowDown')
    await one.keyboard.press('End')
    await start(two)
    for (let i = 0; i < 2; i++) await two.keyboard.press('ArrowDown')
    await two.keyboard.press('End')
    for (const letter of ' and more') {
      await Promise.all([one.keyboard.type(letter), two.keyboard.type(letter === 'm' ? 'M' : letter)])
      await one.waitForTimeout(20)
    }
    await picture(one, 'two-at-once')
    await ready(one)
    await ready(two)
    const now = await words()
    test(
      now.includes('Revenue grows by a tenth. and more') && now.includes('Costs stay where they are. and More'),
      'what both typed is on the server',
    )
    test((await one.locator('.ao-other-caret').count()) > 0, 'each sees the caret of the other')
    await same('after typing at the same moment')
  })
  await scenario('E04 the same paragraph', async () => {
    await start(one)
    await one.keyboard.press('ArrowDown')
    await start(two)
    await two.keyboard.press('ArrowDown')
    await two.keyboard.type('x')
    await one.waitForTimeout(250)
    await one.keyboard.type('yy')
    await one.waitForTimeout(500)
    await picture(one, 'same-paragraph')
    const asked = (await one.locator('dialog').count()) > 0,
      now = async () => {
        await ready(two)
        return words()
      }
    test(
      asked || (await now()).includes('yy'),
      asked ? 'the second one is told that somebody types there' : 'both are kept',
    )
    if (asked) await one.getByRole('button', { name: 'Leave it out', exact: true }).click()
    await same('after typing in one paragraph')
  })
  await scenario('W01 a picture is put in, sized and replaced', async () => {
    const paper = await one.context().newPage(),
      filled = async (colour, name) => {
        await paper.setContent(`<body style="margin:0;background:${colour}">`)
        return {
          name,
          mimeType: 'image/png',
          buffer: await paper.screenshot({ clip: { x: 0, y: 0, width: 320, height: 180 } }),
        }
      },
      green = await filled('rgb(0, 160, 80)', 'green.png'),
      red = await filled('rgb(200, 30, 30)', 'red.png')
    await paper.close()
    const spots = (page, [r, g, b]) =>
      page.evaluate(
        ([x, y, z]) => {
          const c = document.querySelector('.ao-doc-picture'),
            copy = new OffscreenCanvas(c.width, c.height).getContext('2d')
          copy.drawImage(c, 0, 0)
          const { data } = copy.getImageData(0, 0, c.width, c.height)
          let n = 0,
            across = 0,
            down = 0
          for (let i = 0; i < data.length; i += 4)
            if (Math.abs(data[i] - x) + Math.abs(data[i + 1] - y) + Math.abs(data[i + 2] - z) < 12) {
              n++
              across += (i / 4) % c.width
              down += Math.floor(i / 4 / c.width)
            }
          return { n, x: across / n, y: down / n }
        },
        [r, g, b],
      )
    await start(one)
    await one.keyboard.press('ArrowDown')
    await one.keyboard.press('End')
    await item(one, 'Insert', 'Picture')
    await one.locator('input[type=file]').first().setInputFiles(green)
    await one.waitForTimeout(1_200)
    await ready(one)
    await ready(two)
    await start(one)
    await start(two)
    await frames(two)
    await picture(one, 'picture')
    const here = await spots(one, [0, 160, 80]),
      there = await spots(two, [0, 160, 80])
    test(
      here.n > 20_000 && here.n === there.n,
      `the picture is drawn in both windows (${here.n} and ${there.n} points)`,
    )
    const box = await one.locator('.ao-doc-desk').boundingBox(),
      right = box.x + here.x + Math.sqrt((here.n * 16) / 9) / 2,
      middle = [box.x + here.x, box.y + here.y]
    await one.mouse.click(...middle)
    await frames(one)
    test((await one.locator('.ao-doc-over[data-picture="yes"]').count()) === 1, 'a click chooses it')
    await picture(one, 'picture-chosen')
    await one.mouse.move(right, middle[1])
    await one.mouse.down()
    await one.mouse.move(right - 60, middle[1], { steps: 8 })
    await one.mouse.up()
    await ready(one)
    await one.waitForTimeout(500)
    const smaller = await spots(one, [0, 160, 80])
    test(smaller.n > 0 && smaller.n < here.n * 0.95, `dragging its side makes it narrower (${smaller.n} points)`)
    await picture(one, 'picture-sized')
    await one.mouse.click(box.x + smaller.x, box.y + smaller.y, { button: 'right' })
    await frames(one)
    await one
      .getByRole('menuitem', { name: /^Picture/ })
      .locator('visible=true')
      .first()
      .click()
    await one.getByRole('button', { name: 'Replace', exact: true }).click()
    await one.locator('input[type=file]').first().setInputFiles(red)
    await one.waitForTimeout(1_500)
    await ready(one)
    await ready(two)
    await picture(one, 'picture-replaced')
    const gone = await spots(two, [0, 160, 80]),
      now = await spots(two, [200, 30, 30])
    test(
      gone.n === 0 && now.n > 20_000,
      `the other window shows the new picture (${now.n} points, and ${gone.n} of the old one)`,
    )
    await same('a picture')
  })
  await scenario('L09 a number from a spreadsheet', async () => {
    await start(one)
    await one.keyboard.press('End')
    await one.keyboard.press('Enter')
    await one.keyboard.type('Revenue is ')
    await ready(one)
    await item(one, 'Insert', /spreadsheet/)
    await one.getByRole('textbox', { name: 'Find a spreadsheet' }).fill('Halden')
    await one.getByRole('button', { name: 'Find', exact: true }).last().click()
    await one.getByRole('combobox', { name: 'Spreadsheet' }).waitFor()
    await one.getByRole('textbox', { name: 'Cell' }).fill('Model!B4')
    await picture(one, 'link-dialog')
    await one.getByRole('button', { name: 'Link', exact: true }).click()
    await ready(one)
    await one.waitForTimeout(600)
    await picture(one, 'linked')
    test((await words()).includes('412.5'), 'the number is in the document')
    await edit(model, [{ edit: 'setCells', at: 'Assumptions!B5', values: [[500]] }])
    const changed = one.getByRole('button', { name: /linked number/ })
    await changed.waitFor({ timeout: 20_000 }).catch(() => undefined)
    test((await changed.count()) === 1, 'the page says that the number has changed')
    await picture(one, 'link-old')
    if ((await changed.count()) === 1) {
      await changed.click()
      await one
        .getByRole('button', { name: /^Update one/ })
        .first()
        .click()
      await ready(one)
      await one.waitForTimeout(600)
      await picture(one, 'link-updated')
      test((await words()).includes('500'), 'the new number comes after Update')
      test(
        (await cards(one)).join() === 'Revenue is 500',
        `its card has the words around it (${(await cards(one)).join(' | ')})`,
      )
    }
    await same('a linked number')
  })
  await scenario('H01 a chart with numbers from a spreadsheet', async () => {
    await start(one)
    await one.keyboard.press('ArrowDown')
    await one.keyboard.press('End')
    await item(one, 'Insert', 'Chart')
    await one.locator('dialog').getByRole('textbox', { name: 'Title' }).fill('Revenue by year')
    await one.locator('dialog').getByRole('button', { name: 'Add', exact: true }).click()
    await ready(one)
    await picture(one, 'chart')
    await one.getByRole('button', { name: 'Take them from a spreadsheet' }).click()
    await one.getByRole('textbox', { name: 'Find a spreadsheet' }).fill('Halden')
    await one.getByRole('button', { name: 'Find', exact: true }).last().click()
    await one.getByRole('combobox', { name: 'Spreadsheet' }).waitFor()
    await one.getByRole('textbox', { name: 'Cells with the labels and the numbers' }).fill('Model!A3:D4')
    await one.getByRole('combobox', { name: 'Each series is in' }).selectOption('rows')
    await one.getByRole('button', { name: 'Link', exact: true }).click()
    await ready(one)
    await one.waitForTimeout(600)
    await picture(one, 'chart-linked')
    test(
      (await one.getByText('These numbers come from a spreadsheet').count()) === 1,
      'the panel says where the numbers come from',
    )
    test(
      await one.locator('.ao-chart-grid input').evaluateAll((all) => all.some((e) => e.value === '500')),
      'they are the numbers of the spreadsheet',
    )
    await edit(model, [{ edit: 'setCells', at: 'Assumptions!B5', values: [[640]] }])
    const changed = one.getByRole('button', { name: /linked numbers? ha/ })
    await changed.waitFor({ timeout: 20_000 })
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
      (await cards(one)).length === 2 &&
        /^Revenue is 640/.test((await cards(one))[0]) &&
        (await cards(one))[1] === 'Chart 1',
      `the cards stand in the order of the document (${(await cards(one)).join(' | ')})`,
    )
    test(
      !JSON.stringify(await good('fetch', { id, what: 'trace' })).includes('"changed"'),
      'and the server says the same',
    )
    await same('a chart')
  })
  await scenario('L01 cells of a spreadsheet pasted in a document', async () => {
    const tabs = one.locator('.ao-open-name'),
      own = await tabs.first().getAttribute('title'),
      inTree = (says) => one.getByText(says, { exact: true }).first(),
      linked = async () => (await good('fetch', { id, what: 'trace' })).sources.filter((s) => s.id === model).length,
      written = async () => {
        const { notCurrent: _changed, notes: _notes, ...all } = await good('fetch', { id, what: 'content' })
        return JSON.stringify(all)
      },
      before = await linked(),
      more = async () => (await linked()) - before
    const toModel = async (cells) => {
      if ((await tabs.filter({ hasText: 'Halden Foods model' }).count()) > 0)
        await tabs.filter({ hasText: 'Halden Foods model' }).first().click()
      else {
        for (let i = 0; i < 6 && !(await inTree('Halden Foods model').isVisible()); i++) {
          await inTree('My files').click()
          await inTree('Halden Foods model')
            .waitFor({ timeout: 3_000 })
            .catch(() => undefined)
        }
        await inTree('Halden Foods model').click()
      }
      await one.locator('.ao-sheet').waitFor()
      await one.waitForTimeout(600)
      const box = one.getByLabel('Go to a cell or a name')
      await box.fill(cells)
      await box.press('Enter')
      await one.keyboard.press(`${mod}+c`)
      await one.waitForTimeout(200)
    }
    const toNotes = async () => {
        await tabs.filter({ hasText: own }).first().click()
        await ready(one)
        await keys(one)
        await one.keyboard.press(mod === 'Meta' ? 'Meta+ArrowDown' : 'Control+End')
        await frames(one)
      },
      put = async (title) => {
        await one.keyboard.press(`${mod}+v`)
        await ready(one)
        await one.waitForTimeout(500)
        await picture(one, title)
      },
      way = async (name) => {
        await one.getByRole('button', { name: 'Ways to paste' }).click()
        await picture(one, `way-${name}`)
        await one.getByRole('menuitemcheckbox', { name }).click()
        await ready(one)
        await one.waitForTimeout(500)
      }
    await edit(model, [{ edit: 'setCells', at: 'Model!A5', values: [['Costs', 300, 320, 340]] }])
    await toModel('Model!A3:D5')
    await toNotes()
    await put('cells-pasted')
    test((await more()) === 11, `every filled cell is linked (${await more()})`)
    const old = one.getByRole('button', { name: /linked numbers? ha/ })
    await edit(model, [{ edit: 'setCells', at: 'Model!A5', values: [['Costs', 310]] }])
    await old.waitFor({ timeout: 25_000 })
    test(!(await written()).includes('310'), 'nothing changes in the document by itself')
    await old.click()
    await one
      .getByRole('button', { name: /^Update (one|\d+) number/ })
      .first()
      .click()
    await ready(one)
    await one.waitForTimeout(600)
    await picture(one, 'cells-updated')
    test((await written()).includes('310'), 'after Update the table has the new number')
    await edit(model, [{ edit: 'setCells', at: 'Model!A5', values: [['Costs of running']] }])
    await old.waitFor({ timeout: 25_000 })
    await old.click()
    await one
      .getByRole('button', { name: /^Update (one|\d+) number/ })
      .first()
      .click()
    await ready(one)
    await one.waitForTimeout(600)
    test((await written()).includes('Costs of running'), 'and then the new name')
    await same('a linked table')
    await toModel('Model!A3:D5')
    await edit(model, [{ edit: 'setCells', at: 'Model!B5', values: [[315]] }])
    await toNotes()
    await put('cells-twice')
    test((await more()) === 22, `pasted once more (${await more()})`)
    await way('Plain table')
    await picture(one, 'cells-plain')
    const plain = await written()
    test(
      (await more()) === 11 && plain.split('Costs of running').length === 3 && plain.includes('315'),
      'a plain table has the words of the linked one, also when they are newer than the copy, and no link',
    )
    await one.keyboard.press(`${mod}+z`)
    await ready(one)
    await one.waitForTimeout(400)
    test((await more()) === 22, 'undo goes back to the linked table')
    await one.keyboard.press(`${mod}+z`)
    await ready(one)
    await one.waitForTimeout(400)
    test((await more()) === 11, 'and once more to before the paste')
    await toNotes()
    await put('cells-again')
    await way('Picture')
    await picture(one, 'cells-picture')
    const pictured = await words()
    test(
      (await more()) === 11 && pictured.split('Costs of running').length === 2 && pictured.includes('Model!A3:D5'),
      'a picture of the cells',
    )
    await same('a picture of cells')
    await toModel('Model!B5')
    await toNotes()
    await one.keyboard.type('Costs are ')
    await put('one-cell')
    test(
      (await more()) === 12 && (await written()).includes('Costs are 315'),
      'one cell is one linked number in the line',
    )
    await way('Plain number')
    test((await more()) === 11 && (await written()).includes('Costs are 315'), 'and can be a plain one')
    await way('Linked number')
    test((await more()) === 12, 'and a linked one again')
    await one.keyboard.type(' now')
    await ready(one)
    test((await written()).includes('315 now'), 'typing goes on behind it')
    await same('a number in a line')
    await toModel('Model!A4:B5')
    await toNotes()
    await put('small-table')
    test((await more()) === 16, `a small linked table (${await more()})`)
    await put('in-cells')
    test(
      (await more()) === 16,
      `cells pasted in a table take the place of what was there, link for link (${await more()})`,
    )
    test((await one.getByText('The table was too small').count()) === 1, 'and the page says what had no room')
    await way('Plain table')
    test((await more()) === 15, 'and can be plain ones')
    await same('cells in a table')
  })
  await scenario('E05 offline and back', async () => {
    await one.context().setOffline(true)
    await one.waitForTimeout(400)
    await start(one)
    await one.keyboard.press('End')
    await one.keyboard.type(', typed offline')
    const said = await one
      .getByText(/^Offline, /)
      .waitFor({ timeout: 30_000 })
      .then(
        () => true,
        () => false,
      )
    await picture(one, 'offline')
    test(said, 'the page says that it is offline, and that a change waits')
    await start(two)
    await two.keyboard.press('ArrowDown')
    await two.keyboard.press('End')
    await two.keyboard.type(' meanwhile')
    await ready(two)
    await one.context().setOffline(false)
    await one.waitForTimeout(6_000)
    await ready(one)
    const now = await words()
    test(now.includes('typed offline') && now.includes('meanwhile'), 'both are on the server')
    await same('after coming back')
  })
  await scenario('W01 the history and undo', async () => {
    const before = await words()
    await start(one)
    await one.keyboard.press('End')
    await one.keyboard.type(' to undo')
    await ready(one)
    test((await words()).includes('to undo'), 'it is saved')
    await one.keyboard.press(`${mod}+z`)
    await ready(one)
    await one.waitForTimeout(500)
    test((await words()) === before || !(await words()).includes('to undo'), 'and undone on the server')
    await same('after undo')
  })
  await scenario('W08 opened again and again', async () => {
    const first = await drawn(two)
    let other = 0
    for (let i = 0; i < 15; i++) {
      await one.reload()
      await ready(one)
      const now = await drawn(one)
      if (now.every((s, n) => s.equals(first[n]))) continue
      other++
      if (pictures !== undefined)
        for (const [n, s] of [...first, ...now].entries()) await writeFile(`${pictures}/served-anew-${i}-${n}.png`, s)
    }
    test(other === 0, `15 times opened, ${15 - other} times the same pages`)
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
console.log(
  problems === 0 ? 'document through the server: no problems' : `document through the server: ${problems} problems`,
)
process.exitCode = problems === 0 ? 0 : 1
