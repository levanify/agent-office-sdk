import { overHttp } from '../server/over-http.ts'
import { overMcp } from '../server/over-mcp.ts'
import { afterAll, beforeAll, beforeEach, describe, expect, it } from 'vitest'
import type { Page } from 'playwright-core'
import { Schema } from 'effect'
import { giving } from '@office/core'
import { agentOf, whomOf, good, idIn, joins, listIn, type Caller, type Company } from '../server/test-office.ts'
import { cellsOf, saved, toCell, until } from './hands.ts'
import { Site } from './site.ts'

const pageOf = (n: number): string => `${n + 3} 0 obj << /Type /Page /Parent 2 0 R /MediaBox [0 0 300 400] >> endobj\n`
const filing = (pages: number): Uint8Array =>
  new TextEncoder().encode(
    `%PDF-1.4\n1 0 obj << /Type /Catalog /Pages 2 0 R >> endobj\n2 0 obj << /Type /Pages /Kids [${Array.from({ length: pages }, (_, n) => `${n + 3} 0 R`).join(' ')}] /Count ${pages} >> endobj\n${Array.from({ length: pages }, (_, n) => pageOf(n)).join('')}trailer << /Root 1 0 R >>\n%%EOF`,
  )
describe('working in a file in our own app', () => {
  let site: Site, acme: Company, boss: Caller, ben: Caller
  const model = async (title: string, who = boss): Promise<string> => {
    const id = idIn(await who.do('create', { type: 'spreadsheet', title, in: acme.shared }))
    await who.edit(id, [
      {
        edit: 'setCells',
        at: 'Sheet1!A1',
        values: [
          ['Revenue', 60],
          ['Costs', 20],
        ],
      },
    ])
    return id
  }
  const opens = async (who: Caller, id: string) => {
    const made = await site.as(who, `/files/${id}`)
    await made.page.getByRole('grid').waitFor()
    await made.page
      .getByRole('status')
      .filter({ hasText: /Saved|You can look/ })
      .waitFor()
    return made
  }
  const asks = (page: Page, title: string | RegExp) =>
    page.getByRole('dialog').filter({ has: page.getByRole('heading', { name: title }) })
  let offset = 0
  beforeEach(() => {
    const minute = 60_000
    offset += minute - ((Date.now() + offset) % minute)
  })
  beforeAll(async () => {
    site = await Site.open({}, () => new Date(Date.now() + offset))
    acme = await site.found()
    boss = acme.boss
    ben = await joins(site.office, acme, 'ben', 'editor')
  }, 240_000)
  afterAll(async () => {
    await site.close()
  })

  it('L09 opens the filing behind a number beside the file, at the cited page', async () => {
    const id = await model('Cited'),
      bytes = filing(12),
      sent = await boss.do('upload', { name: 'Annual report.pdf', size: bytes.length })
    await fetch(idIn(sent, 'url'), {
      method: 'PUT',
      body: Buffer.from(bytes),
      headers: { 'content-type': 'application/octet-stream' },
    })
    await boss.edit(id, [{ edit: 'citeSource', at: 'Sheet1!B1', upload: idIn(sent, 'uploadId'), page: 7, quote: '60' }])
    const { page, context, problems } = await opens(boss, id),
      source = page.getByRole('complementary', { name: 'Source', exact: true })
    await toCell(page, 'B1')
    await page.getByRole('button', { name: 'Sources' }).click()
    await page.getByRole('button', { name: 'Open page 7' }).click()
    await source.getByText('Page 7 of 12').waitFor()
    await source.getByText('Annual report.pdf').waitFor()
    expect(await source.locator('iframe').getAttribute('src')).toMatch(/^blob:.*#page=7$/)
    await page.getByRole('grid').waitFor()
    await source.getByRole('button', { name: 'Close' }).click()
    expect(await source.count()).toBe(0)
    expect(problems.filter((problem) => !problem.includes('401'))).toEqual([])
    await context.close()
  })
  it('U08 asks what to do with words that could not be saved, without taking the keys, and "Type it again" saves them', async () => {
    const id = await model('Typed again'),
      { page, context } = await opens(ben, id)
    await context.setOffline(true)
    await toCell(page, 'B1')
    await page.keyboard.type('75')
    await page.keyboard.press('Enter')
    await page.getByText('Offline').first().waitFor()
    await boss.edit(id, [{ edit: 'setCells', at: 'Sheet1!B1', values: [[61]] }])
    await toCell(page, 'D5')
    await page.keyboard.type('half ')
    await context.setOffline(false)
    await until(() => page.getByText('Offline').count(), 0)
    await page.keyboard.type('a word')
    await page.keyboard.press('Enter')
    await until(() => cellsOf(boss, id, 'Sheet1!D5'), [['half a word']])
    const lost = asks(page, 'Somebody else changed this meanwhile')
    await lost.getByText('75', { exact: true }).waitFor()
    expect(await cellsOf(boss, id, 'Sheet1!B1')).toEqual([[61]])
    await lost.getByRole('button', { name: 'Type it again' }).click()
    await page.keyboard.press('Enter')
    await saved(page)
    expect(await cellsOf(boss, id, 'Sheet1!B1')).toEqual([[75]])
    await context.close()
  })
  it('S04 moves a column in the editor and reverses the move over MCP', async () => {
    const id = await model('Axis moves'),
      auth = await agentOf(boss),
      http = overHttp(auth, site.address).caller,
      mcp = overMcp(auth, site.address)
    await http.edit(id, [{ edit: 'setCells', at: 'Sheet1!C1', values: [[13, 17, '=C1*2']] }])
    const { page, context } = await opens(boss, id)
    await toCell(page, 'D1')
    await page.getByRole('button', { name: 'Insert and delete' }).click()
    await page.getByRole('menuitem', { name: 'Move columns left', exact: true }).click({ timeout: 5000 })
    await saved(page)
    await until(() => cellsOf(mcp, id, 'Sheet1!C1:E1'), [[17, 13, 26]])
    await mcp.edit(id, [{ edit: 'moveAxes', range: 'Sheet1!C:C', before: 'Sheet1!E:E' }])
    expect(await cellsOf(http, id, 'Sheet1!C1:E1')).toEqual([[13, 17, 26]])
    await context.close()
  })

  it('S13 keeps two personal views separate across editor, HTTP, MCP and tab reload', async () => {
    const id = await model('Territories'),
      http = overHttp(await agentOf(boss), site.address).caller,
      mcp = overMcp(await agentOf(ben), site.address)
    const place = 'Sheet1!D4:E8',
      values = [
        ['Team', 'Qty'],
        ['East', 1],
        ['West', 2],
        ['East', 3],
        ['West', 4],
      ]
    await http.edit(id, [{ edit: 'setCells', at: 'Sheet1!D4', values }])
    const ask = (value: string) => ({
      id,
      place,
      what: 'object',
      filterView: { name: 'Mine', columns: [{ column: 'Team', values: [value] }] },
    })
    const [east, west] = await Promise.all([http.do('fetch', ask('East')), mcp.do('fetch', ask('West'))])
    expect(east).toMatchObject({ objects: [{ place: 'Sheet1!5:5' }, { place: 'Sheet1!7:7' }] })
    expect(west).toMatchObject({ objects: [{ place: 'Sheet1!6:6' }, { place: 'Sheet1!8:8' }] })
    const [a, b] = await Promise.all([opens(boss, id), opens(ben, id)])
    const filters = async (page: Page, start = 'D4'): Promise<void> => {
      await toCell(page, start)
      await page.getByRole('button', { name: 'Data', exact: true }).click({ timeout: 5000 })
      await page.getByRole('menuitem', { name: 'Personal filters' }).click({ timeout: 5000 })
    }
    const choose = async (page: Page, team: string): Promise<void> => {
      await filters(page, 'D5')
      await page.getByRole('textbox', { name: 'View name' }).fill('Mine')
      await page.getByRole('textbox', { name: 'Show this value' }).fill(team)
      await page.getByRole('button', { name: 'Save and apply' }).click({ timeout: 5000 })
      await page.getByRole('button', { name: /Clear my filter.*Mine/ }).waitFor({ timeout: 5000 })
    }
    const second = async (page: Page): Promise<string> => {
      await toCell(page, 'D4')
      await page.keyboard.press('ArrowDown')
      await page.keyboard.press('ArrowDown')
      return page.getByLabel('Go to a cell or a name').inputValue()
    }
    try {
      await choose(a.page, 'East')
      await choose(b.page, 'West')
      expect(await b.page.getByLabel('Go to a cell or a name').inputValue()).not.toBe('D5')
      expect(await second(a.page)).toBe('D7')
      expect(await second(b.page)).toBe('D8')
      await a.page.reload()
      await a.page.getByRole('grid').waitFor()
      await filters(a.page)
      await a.page.getByRole('button', { name: 'Apply Mine' }).click({ timeout: 5000 })
      expect(await second(a.page)).toBe('D7')
      await a.page.getByRole('button', { name: /Clear my filter/ }).click()
      expect(await second(a.page)).toBe('D6')
      expect(await second(b.page)).toBe('D8')
      expect(await cellsOf(http, id, place)).toEqual(values)
    } finally {
      await a.context.close()
      await b.context.close()
    }
  }, 60_000)

  it('S25 pastes both columns together and identifies each failed row before saving', async () => {
    const id = await model('Limits'),
      auth = await agentOf(boss),
      http = overHttp(auth, site.address).caller,
      mcp = overMcp(auth, site.address)
    const at = 'Sheet1!D4',
      place = 'Sheet1!D4:E5',
      values = [
        [2, 6],
        [1, 4],
      ]
    await mcp.edit(id, [
      { edit: 'setCells', at, values },
      { edit: 'setInputRule', range: 'Sheet1!E4:E5', rule: { allow: 'formula', formula: '=E4>D4' } },
    ])
    const { page, context } = await opens(boss, id)
    const paste = async (text: string): Promise<void> => {
      await toCell(page, 'D4')
      await page.evaluate((data) => {
        const clipboardData = new DataTransfer()
        clipboardData.setData('text/plain', data)
        document.activeElement?.dispatchEvent(
          new ClipboardEvent('paste', { clipboardData, bubbles: true, cancelable: true }),
        )
      }, text)
    }
    try {
      await paste('8\t7\n4\t3')
      await page
        .getByText(/Sheet1!E4.*Sheet1!E5/)
        .first()
        .waitFor({ timeout: 8000 })
      expect(await cellsOf(http, id, place)).toEqual(values)
      await page.keyboard.press('Escape')
      await paste('3\t4\n7\t8')
      await until(
        () => cellsOf(http, id, place),
        [
          [3, 4],
          [7, 8],
        ],
        10,
      )
    } finally {
      await context.close()
    }
  })

  it('S04 previews duplicate row IDs in both APIs and removes only the matching row from the editor', async () => {
    const id = await model('Orders'),
      auth = await agentOf(boss),
      http = overHttp(auth, site.address).caller,
      mcp = overMcp(auth, site.address)
    const place = 'Sheet1!D4:F7',
      duplicates = { keys: ['D', 'E'] },
      ask = { id, what: 'object', place, duplicates }
    await http.edit(id, [
      {
        edit: 'setCells',
        at: 'Sheet1!D4',
        values: [
          ['Item', 'Units', 'Name'],
          ['Tea', 2, 'Lee'],
          ['TEA', 2, 'Mae'],
          ['Tea', 4, 'Ben'],
        ],
      },
    ])
    const preview = await mcp.do('fetch', ask)
    expect(preview).toMatchObject({ objects: [{ kind: 'duplicate', place: 'Sheet1!6:6', text: 'Sheet1!5:5' }] })
    const result = Schema.decodeUnknownSync(
      Schema.Struct({ objects: Schema.Array(Schema.Struct({ id: Schema.String.check(Schema.isMinLength(1)) })) }),
    )(preview)
    expect(await http.do('fetch', ask)).toMatchObject(result)
    const { page, context } = await opens(boss, id)
    try {
      await toCell(page, 'D4')
      await page.getByRole('button', { name: 'Data', exact: true }).click({ timeout: 5000 })
      await page.getByRole('menuitem', { name: 'Remove duplicates' }).click({ timeout: 5000 })
      const apply = page.getByRole('button', { name: 'Delete duplicate rows' })
      expect(await apply.isDisabled({ timeout: 5000 })).toBe(true)
      await page.getByRole('textbox', { name: /Key columns/ }).fill('D,E')
      await apply.click({ timeout: 5000 })
      await until(() => cellsOf(http, id, 'Sheet1!F5:F6'), [['Lee'], ['Ben']], 10)
      await mcp.edit(id, [{ edit: 'deleteRows', rows: 'Sheet1!D4:F6', duplicates: { keys: ['D'], keep: 'last' } }])
      await until(() => cellsOf(http, id, 'Sheet1!F5'), [['Ben']], 10)
    } finally {
      await context.close()
    }
  })

  it('S01 checks a split collision over HTTP and MCP and writes to an empty destination', async () => {
    const id = await model('Contacts'),
      auth = await agentOf(boss),
      http = overHttp(auth, site.address).caller,
      mcp = overMcp(auth, site.address)
    const place = 'Sheet1!D4',
      split = { delimiter: ',' },
      ask = { what: 'object', id, place, split }
    await mcp.edit(id, [{ edit: 'setCells', at: place, values: [['"Lee, Mae",009', 'Existing']] }])
    for (const caller of [http, mcp])
      expect(await caller.do('fetch', ask)).toMatchObject({
        objects: [
          { kind: 'field', text: 'Lee, Mae' },
          { kind: 'collision', text: '009', place: 'Sheet1!E4' },
        ],
      })
    await mcp.edit(id, [{ edit: 'splitText', range: place, ...split, destination: 'Sheet1!G4' }])
    await until(() => cellsOf(http, id, 'Sheet1!G4:H4'), [['Lee, Mae', '009']], 10)
    expect(await cellsOf(http, id, 'Sheet1!E4')).toEqual([['Existing']])
  })

  it('S01 requires approval of collisions in an editor with splitText announced', async () => {
    const preview = await Site.open({
      announced: {
        announced: { 'edit spreadsheet splitText': '2026-12-20', 'edit spreadsheet setCells': '2026-12-20' },
        able: {},
      },
    })
    try {
      const company = await preview.found(),
        http = company.boss
      const id = idIn(await http.do('create', { type: 'spreadsheet', title: 'Contacts', in: company.shared }))
      await http.edit(id, [{ edit: 'setCells', at: 'Sheet1!D4', values: [['"Lee, Mae",009', 'Existing']] }])
      const { page } = await preview.as(http, `/files/${id}`)
      await page.getByRole('grid').waitFor()
      await page.getByRole('status').filter({ hasText: /Saved/ }).waitFor()
      await toCell(page, 'D4')
      await page.getByRole('button', { name: 'Data', exact: true }).click({ timeout: 5000 })
      await page.getByRole('menuitem', { name: 'Split text into columns' }).click({ timeout: 5000 })
      const apply = page.getByRole('button', { name: 'Split', exact: true })
      expect(await apply.isDisabled({ timeout: 5000 })).toBe(true)
      await page.getByRole('checkbox', { name: /Overwrite.*E4/ }).check({ timeout: 5000 })
      await apply.click({ timeout: 5000 })
      await until(() => cellsOf(http, id, 'Sheet1!D4:E4'), [['Lee, Mae', '009']], 10)
    } finally {
      await preview.close()
    }
  })

  it('S25 toggles a custom checkbox from the grid and exposes the recalculated result to an agent', async () => {
    const id = await model('Checklist'),
      auth = await agentOf(boss),
      http = overHttp(auth, site.address).caller,
      mcp = overMcp(auth, site.address)
    const range = 'Sheet1!D4:D6',
      place = 'Sheet1!D4:E4'
    await mcp.edit(id, [
      { edit: 'setCells', at: 'Sheet1!D4', values: [['Pending', '=COUNTIF(D4:D6,"Done")']] },
      { edit: 'setInputRule', range, rule: { allow: 'checkbox', checked: 'Done', unchecked: 'Pending' } },
    ])
    const { page, context } = await opens(boss, id)
    try {
      await toCell(page, 'D4')
      await page.getByRole('checkbox', { name: 'Pending', exact: true }).check({ timeout: 8000 })
      await until(() => cellsOf(http, id, place), [['Done', 1]], 10)
      expect(await mcp.do('fetch', { id, what: 'content', place: 'Sheet1!D4' })).toMatchObject({
        cells: [[{ checkbox: { on: true, checked: 'Done', unchecked: 'Pending' } }]],
      })
      await page.getByRole('checkbox', { name: 'Done', exact: true }).uncheck({ timeout: 8000 })
      await until(() => cellsOf(http, id, place), [['Pending', 0]], 10)
    } finally {
      await context.close()
    }
  })

  it('S28 draws two shapes, labels one over HTTP and connects the pair over MCP', async () => {
    const id = await model('Process'),
      auth = await agentOf(boss),
      http = overHttp(auth, site.address).caller,
      mcp = overMcp(auth, site.address)
    const { page, context } = await opens(boss, id)
    try {
      const where = async () =>
        listIn(
          await http.do('fetch', { id, what: 'outline' }),
          'outline',
          Schema.Struct({ title: Schema.String, place: Schema.String }),
        )
          .filter((o) => o.title.startsWith('Drawing'))
          .map((o) => o.title)
      const names: string[] = []
      for (const { cell, kind } of [
        { cell: 'D4', kind: 'Rectangle' },
        { cell: 'J9', kind: 'Diamond' },
      ]) {
        await toCell(page, cell)
        await page.getByRole('button', { name: 'Shapes', exact: true }).click({ timeout: 5000 })
        await page.getByRole('menuitem', { name: kind, exact: true }).click({ timeout: 5000 })
        names.push('Drawing Shape ' + (names.length + 1))
        await until(where, names, 10)
      }
      await http.edit(id, [{ edit: 'placeOnSheet', shape: 'Sheet1!Shape 1', text: 'Ready' }])
      await mcp.edit(id, [{ edit: 'addShape', kind: 'connector', from: 'Sheet1!Shape 1', to: 'Sheet1!Shape 2' }])
      expect(await where()).toEqual(['Drawing Shape 1 · Ready', 'Drawing Shape 2', 'Drawing Connector 1'])
    } finally {
      await context.close()
    }
  })

  it('S28 inserts a picture over the active cell and moves it from MCP', async () => {
    const id = await model('Image placement'),
      auth = await agentOf(boss),
      http = overHttp(auth, site.address).caller,
      mcp = overMcp(auth, site.address)
    const { page, context } = await opens(boss, id)
    try {
      await toCell(page, 'D4')
      const buffer = Buffer.from(
        'iVBORw0KGgoAAAANSUhEUgAAAAQAAAACCAIAAADwyuo0AAAAEUlEQVR42mP4z8AARwzIHAA30QP93lYYrgAAAABJRU5ErkJggg==',
        'base64',
      )
      await page
        .getByLabel('Add picture', { exact: true })
        .setInputFiles({ name: 'Logo.png', mimeType: 'image/png', buffer }, { timeout: 10_000 })
      const where = async () =>
        listIn(
          await http.do('fetch', { id, what: 'outline' }),
          'outline',
          Schema.Struct({ title: Schema.String, place: Schema.String }),
        )
          .filter((o) => o.title.includes('Picture'))
          .map((o) => o.place)
      await until(where, ['Sheet1!D4'], 15)
      await mcp.edit(id, [{ edit: 'placeOnSheet', shape: 'Sheet1!Picture 1', at: 'Sheet1!D6', width: 80, height: 40 }])
      expect(await where()).toEqual(['Sheet1!D6'])
    } finally {
      await context.close()
    }
  })

  it('S07 styles a selected phrase in the editor and clears only that phrase over MCP', async () => {
    const id = await model('Run styles'),
      auth = await agentOf(boss),
      http = overHttp(auth, site.address).caller,
      mcp = overMcp(auth, site.address)
    const at = 'Sheet1!D1'
    await http.edit(id, [
      { edit: 'setCells', at, values: [['Sales grew']] },
      { edit: 'setTextStyle', at, from: 6, to: 10, font: { italic: true } },
    ])
    const { page, context } = await opens(boss, id)
    await toCell(page, 'D1')
    await page.keyboard.press('ControlOrMeta+1')
    const text = page.getByLabel('Select the text to format')
    await text.focus({ timeout: 5000 })
    await text.press('Home')
    for (let i = 0; i < 5; i++) await text.press('Shift+ArrowRight')
    await page.getByRole('button', { name: 'Bold selection' }).click({ timeout: 5000 })
    await saved(page)
    const read = async (who: Caller) => (await who.do('fetch', { id, what: 'content', place: at }))['cells']
    await expect
      .poll(() => read(mcp), { timeout: 5000 })
      .toMatchObject([
        [
          {
            value: 'Sales grew',
            runs: [{ text: 'Sales', font: { bold: true } }, { text: ' ' }, { text: 'grew', font: { italic: true } }],
          },
        ],
      ])
    await mcp.edit(id, [{ edit: 'setTextStyle', at, from: 0, to: 5, font: null }])
    expect(await read(http)).toMatchObject([
      [{ value: 'Sales grew', runs: [{ text: 'Sales ' }, { text: 'grew', font: { italic: true } }] }],
    ])
    await context.close()
  })
  it('L01 P04 asks the person before an edit shows numbers to somebody who could not see them', async () => {
    const hidden = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Salaries' })),
      open = await model('Open to Ben')
    await boss.edit(hidden, [{ edit: 'setCells', at: 'Sheet1!A1', values: [[900]] }])
    const { page, context } = await opens(boss, open),
      links = async (): Promise<void> => {
        await toCell(page, 'D1')
        await page.getByRole('button', { name: 'Insert and delete' }).click()
        await page.getByRole('menuitem', { name: 'Number from another file' }).click()
        const question = asks(page, 'Take numbers from another file')
        await question.getByLabel('Find a spreadsheet').fill('Salaries')
        await question.getByRole('button', { name: 'Find' }).click()
        await question.getByRole('combobox', { name: 'Spreadsheet' }).waitFor()
        await question.getByLabel('Its cells').fill('Sheet1!A1')
        await question.getByRole('button', { name: 'Link', exact: true }).click()
      }
    await links()
    await page.getByRole('button', { name: 'No, leave it' }).click()
    await until(() => page.getByRole('dialog').count(), 0)
    expect(await cellsOf(ben, open, 'Sheet1!D1')).toEqual([[null]])
    await links()
    await page.getByRole('button', { name: 'Yes, go ahead' }).click()
    await until(() => cellsOf(ben, open, 'Sheet1!D1'), [[900]])
    await context.close()
  })
  it('C05 shows a clash with every side and what the agent suggests, and puts the draft in after the person has chosen', async () => {
    const id = await model('Reviewed'),
      agent = await agentOf(boss),
      draft = idIn(
        await agent.edit(id, [{ edit: 'setCells', at: 'Sheet1!B1', values: [[70]] }], { draft: 'new' }),
        'draft',
      )
    await ben.edit(id, [{ edit: 'setCells', at: 'Sheet1!B1', values: [[65]] }])
    await boss.send('merge', { id, draft, baseRevision: 2, changeId: boss.changeId() })
    const items = listIn(
      await boss.do('fetch', { id, what: 'draft', draft }),
      'clashes',
      Schema.Struct({ item: Schema.String }),
    )
    for (const { item } of items)
      await agent.do('decide', { id: draft, decisions: [{ item, choice: 'draft', why: 'It matches the contract' }] })
    const { page, context } = await site.as(boss, `/review/${id}?draft=${draft}`),
      clash = page.locator('.ao-clashes > li').first()
    await clash.getByText('When the draft began').waitFor()
    const words = await clash.innerText()
    for (const part of ['Sheet1!B1', '60', '65', '70', 'Changed in the file by ben', 'It matches the contract'])
      expect(words).toContain(part)
    expect(await page.getByRole('button', { name: 'Put the draft in' }).isDisabled()).toBe(true)
    await page.getByRole('button', { name: /^Take the agent's suggestion for/ }).click()
    await page.getByText('Every place is decided').waitFor()
    await page.getByRole('button', { name: 'Put the draft in' }).click()
    await page.getByRole('grid').waitFor()
    expect(await cellsOf(boss, id, 'Sheet1!B1')).toEqual([[70]])
    await context.close()
  })
  it('T16 chooses several places in one call, and shows in the history who kept the file as it is', async () => {
    const id = await model('Kept'),
      set = (first: number, second: number) => [{ edit: 'setCells', at: 'Sheet1!B1', values: [[first], [second]] }],
      draft = idIn(await ben.edit(id, set(70, 30), { draft: 'new' }), 'draft')
    await ben.edit(id, set(65, 25))
    expect(await ben.send('merge', { id, draft, baseRevision: 2, changeId: ben.changeId() })).toMatchObject({
      status: 'needs_review',
    })
    const { page, context } = await site.as(boss, `/review/${id}?draft=${draft}`),
      sent: string[] = []
    page.on('request', (request) => {
      if (request.url().endsWith('/v1/decide')) sent.push(request.url())
    })
    await page.getByLabel('Choose several').check()
    await page.getByText('2 chosen').waitFor()
    await page.getByRole('button', { name: 'Keep what is in the file' }).click()
    await page.getByText('Every place is decided').waitFor()
    expect(sent.length).toBe(1)
    await page.getByRole('button', { name: 'Put the draft in' }).click()
    await page.getByText('The file stays as it is, and its history says who decided that').waitFor()
    await page.getByRole('grid').waitFor()
    expect(await cellsOf(boss, id, 'Sheet1!B1:B2')).toEqual([[65], [25]])
    await page.getByRole('button', { name: 'History' }).click()
    const history = page.getByRole('complementary', { name: 'History' })
    await history
      .getByRole('button', { name: /^Kept the file, and took nothing from a draft/ })
      .first()
      .click()
    for (const place of ['Sheet1!B1', 'Sheet1!B2'])
      await history.getByText(`${place}: boss kept what was in the file`).waitFor()
    expect(await history.getByRole('button', { name: 'Take back' }).count()).toBe(0)
    await history.getByRole('button', { name: /^More for Kept the file/ }).click()
    await page.getByRole('menuitem', { name: 'Go back to this version' }).waitFor()
    expect(await page.getByRole('menuitem', { name: /^Take / }).count()).toBe(0)
    await page.keyboard.press('Escape')
    await history
      .getByRole('button', { name: /^Set cells/ })
      .first()
      .click()
    expect(await history.getByRole('button', { name: 'Take back' }).count()).toBeGreaterThan(0)
    await context.close()
  })
  it('C07 hides what an older server does not know yet, and keeps the rest', async () => {
    const id = await model('Older server'),
      commentBox = (page: Page) => page.getByLabel(/^Comment on /)
    const now = await opens(boss, id)
    await now.page.getByRole('button', { name: /^Comments/ }).click()
    await commentBox(now.page).waitFor()
    await now.context.close()
    const { page, context } = await site.as(boss, '/bin')
    await page.route('**/v1/fetch', async (route) => {
      if (!(route.request().postData() ?? '').includes('"edits"')) {
        await route.continue()
        return
      }
      const answer = await route.fetch(),
        known = Schema.decodeUnknownSync(giving({ edits: Schema.Array(giving({ name: Schema.String })) }))(
          await answer.json(),
        )
      await route.fulfill({
        response: answer,
        json: { ...known, edits: known.edits.filter(({ name }) => name !== 'addComment') },
      })
    })
    await page.goto(`${site.address}/files/${id}`)
    await page.getByRole('grid').waitFor()
    await page.getByRole('button', { name: /^Comments/ }).click()
    await page.getByText('No open comments').waitFor()
    expect(await commentBox(page).count()).toBe(0)
    await toCell(page, 'D1')
    await page.keyboard.type('works')
    await page.keyboard.press('Enter')
    await until(() => cellsOf(boss, id, 'Sheet1!D1'), [['works']])
    await context.close()
  })
  it('P02 lets a person who may only look see everything, and offers no way to change it', async () => {
    const eve = await joins(site.office, acme, 'eve'),
      id = await model('Only to look at')
    good(
      await boss.approve(
        await boss.send('share', {
          id,
          change: { kind: 'give', to: whomOf(acme, 'eve'), role: 'viewer' },
          changeId: boss.changeId(),
        }),
      ),
    )
    const { page, context } = await opens(eve, id)
    for (const name of ['Share', 'History', /^Comments/])
      expect(await page.getByRole('button', { name, exact: true }).count()).toBe(0)
    await toCell(page, 'B1')
    await page.keyboard.type('5')
    await page.keyboard.press('Enter')
    expect(await page.getByRole('status').filter({ hasText: 'You can look' }).count()).toBe(1)
    expect(await page.getByRole('dialog').count()).toBe(0)
    expect(await cellsOf(boss, id, 'Sheet1!B1')).toEqual([[60]])
    await context.close()
  })
  it('V11 reuses immutable app assets for a repeat visit by the same browser [cap:WORK-K3]', async () => {
    const id = await model('Cached visit')
    const { page, context, problems } = await opens(boss, id)
    const transfers = () =>
      page.evaluate(() =>
        performance
          .getEntriesByType('resource')
          .flatMap((entry) =>
            entry instanceof PerformanceResourceTiming && new URL(entry.name).pathname.startsWith('/assets/')
              ? [{ name: entry.name, bytes: entry.transferSize }]
              : [],
          ),
      )
    const first = await transfers()
    expect(first.some(({ bytes }) => bytes > 0)).toBe(true)
    await page.goto(`${site.address}/files/${id}`)
    await page.getByRole('grid').waitFor()
    await saved(page)
    await page.getByRole('button', { name: /^Comments/ }).click()
    await page.getByLabel(/^Comment on /).waitFor()
    const again = await transfers()
    expect(again.map(({ name }) => name).sort()).toEqual(first.map(({ name }) => name).sort())
    expect(again.every(({ bytes }) => bytes === 0)).toBe(true)
    expect(problems).toEqual([])
    await context.close()
  })
})
