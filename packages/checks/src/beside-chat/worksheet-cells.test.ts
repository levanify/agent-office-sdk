import type { Page } from 'playwright-core'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { given, sheetWith } from '../server/changed-in-office.ts'
import type { Caller } from '../server/test-office.ts'
import { unpackFiles } from '@office/ooxml'
import { cellsOf, saved, toCell, until } from './hands.ts'
import { Site } from './site.ts'

const opened = async (page: Page) => {
  await page.getByRole('grid').waitFor()
  await saved(page)
}
const press = async (page: Page, name: string) => {
  await page.getByRole('button', { name, exact: true }).click()
  await saved(page)
}
const undo = async (page: Page) => {
  await page.getByRole('button', { name: /^Undo \(/ }).click()
  await saved(page)
}
const redo = async (page: Page) => {
  await page.getByRole('button', { name: /^Redo \(/ }).click()
  await saved(page)
}
const lookAt = async (who: Caller, id: string, cell: string) => {
  const { objects } = Schema.decodeUnknownSync(
    Schema.Struct({ objects: Schema.Array(Schema.Struct({ text: Schema.String })) }),
  )(await who.do('fetch', { id, what: 'object', place: `Sheet1!@formats:${cell}` }))
  return Schema.decodeUnknownSync(Schema.Record(Schema.String, Schema.Unknown))(JSON.parse(objects[0]?.text ?? '{}'))
}
const shownIn = async (who: Caller, id: string, place: string) =>
  Schema.decodeUnknownSync(
    Schema.Struct({
      cells: Schema.Array(
        Schema.Array(Schema.Struct({ value: Schema.Unknown, shown: Schema.optional(Schema.String) })),
      ),
    }),
  )(await who.read(id, { place })).cells.map((row) => row.map((cell) => cell.shown ?? cell.value))

it('S19 S01 drags dates and formulas up from their corner, then finds, replaces and returns to one cell [cap:SH-08] [cap:SH-09]', async () => {
  const site = await Site.open()
  try {
    const { boss, shared } = await site.found()
    const id = await sheetWith(boss, 'Dates', [], shared)
    await boss.edit(id, [
      {
        edit: 'setCells',
        at: 'Sheet1!A4',
        values: [[{ kind: 'date', date: '2024-03-01' }, '=C4*2', 4]],
      },
      { edit: 'setCells', at: 'Sheet1!C1', values: [[1], [2], [3]] },
      { edit: 'setCells', at: 'Sheet1!E9', values: [['North gate'], ['gate'], ['=B4*100']] },
      { edit: 'setSize', columns: 'Sheet1!A:B', size: 60 },
      { edit: 'setSize', rows: 'Sheet1!1:4', size: 30 },
    ])
    const { page } = await site.as(boss, '/files/' + id)
    await opened(page)
    await toCell(page, 'A4:B4')
    const grid = await page.locator('.ao-grid-scroll').boundingBox()
    if (grid === null) throw new Error('The grid is not visible')
    const corner = { x: grid.x + 34 + 160, y: grid.y + 22 + 160 }
    await page.mouse.move(corner.x, corner.y)
    await page.mouse.down()
    await page.mouse.move(corner.x - 40, corner.y - 100, { steps: 6 })
    await page.mouse.move(corner.x - 40, corner.y - 140, { steps: 4 })
    await page.mouse.up()
    const filled = [
      [45349, 2],
      [45350, 4],
      [45351, 6],
      [45352, 8],
    ]
    await until(() => cellsOf(boss, id, 'Sheet1!A1:B4'), filled)
    await saved(page)
    await undo(page)
    await until(
      () => cellsOf(boss, id, 'Sheet1!A1:B3'),
      Array.from({ length: 3 }, () => [null, null]),
    )
    await redo(page)
    await until(() => cellsOf(boss, id, 'Sheet1!A1:B4'), filled)

    await page.keyboard.press('ControlOrMeta+f')
    const find = page.getByLabel('Find', { exact: true })
    await page.getByLabel('Look in').selectOption('shown')
    await find.fill('800')
    await find.press('Enter')
    const here = page.getByLabel('Go to a cell or a name')
    await until(() => here.inputValue(), 'E11')
    await page.getByLabel('Look in').selectOption('typed')
    await find.fill('gate')
    await page.getByLabel('Replace with').fill('door')
    await page.getByLabel('Match the whole cell').check()
    await page.getByRole('button', { name: 'Replace all', exact: true }).click()
    await until(() => cellsOf(boss, id, 'Sheet1!E9:E11'), [['North gate'], ['door'], [800]])
    await page.getByLabel('Match the whole cell').uncheck()
    await find.press('Enter')
    await until(() => here.inputValue(), 'E9')
    await saved(page)
    await page.reload()
    await opened(page)
    expect(await cellsOf(boss, id, 'Sheet1!E9:E11')).toEqual([['North gate'], ['door'], [800]])
  } finally {
    await site.close()
  }
}, 120_000)

it('S07 styles half of a linked cell, borders and wraps a range, and switches display codes from the format panel [cap:SH-10] [cap:SH-11] [cap:SH-12]', async () => {
  const site = await Site.open({
    announced: {
      announced: { 'edit spreadsheet setTextStyle': '2026-12-20', 'edit spreadsheet setStyle': '2026-12-20' },
      able: {},
    },
  })
  try {
    const { boss, shared } = await site.found()
    const id = await sheetWith(boss, 'Looks', [['Open the report', 'A heading over two lines', -1234.5]], shared)
    await boss.edit(id, [
      { edit: 'setTextStyle', at: 'Sheet1!A1', from: 9, to: 15, font: { italic: true } },
      { edit: 'setHyperlink', at: 'Sheet1!A1', to: 'https://example.com/report' },
    ])
    const { page } = await site.as(boss, '/files/' + id)
    await opened(page)
    await toCell(page, 'A1')
    await page.keyboard.press('ControlOrMeta+1')
    const words = page.getByLabel('Select the text to format')
    await words.focus()
    await words.press('Home')
    for (let i = 0; i < 4; i++) await words.press('Shift+ArrowRight')
    await press(page, 'Bold selection')
    const runs = async () =>
      Schema.decodeUnknownSync(
        Schema.Struct({
          cells: Schema.Array(
            Schema.Array(
              Schema.Struct({
                runs: Schema.Array(
                  Schema.Struct({
                    text: Schema.String,
                    font: Schema.optional(
                      Schema.Struct({ bold: Schema.optional(Schema.Boolean), italic: Schema.optional(Schema.Boolean) }),
                    ),
                  }),
                ),
              }),
            ),
          ),
        }),
      )(await boss.read(id, { place: 'Sheet1!A1' })).cells[0]?.[0]?.runs.map(({ text, font }) => [
        text,
        font?.bold === true,
        font?.italic === true,
      ])
    await until(runs, [
      ['Open', true, false],
      [' the ', false, false],
      ['report', false, true],
    ])
    expect(new TextDecoder().decode(unpackFiles(await given(boss, id)).get('xl/worksheets/sheet1.xml'))).toMatch(
      /<hyperlink [^>]*ref="A1"/,
    )

    await toCell(page, 'A1:B1')
    await page.getByRole('checkbox', { name: 'Wrap text' }).check()
    await saved(page)
    await page.getByRole('combobox', { name: 'Across', exact: true }).selectOption('centre')
    await saved(page)
    await press(page, 'All')
    const alignment = async () => (await lookAt(boss, id, 'B1'))['alignment']
    const centred = { across: 'centre', down: 'bottom', wrap: true, shrink: false, indent: 0, turn: 0 }
    await until(alignment, centred)
    expect(
      Object.keys(
        Schema.decodeUnknownSync(Schema.Record(Schema.String, Schema.Unknown))(
          (await lookAt(boss, id, 'B1'))['borders'],
        ),
      ).toSorted(),
    ).toEqual(['bottom', 'left', 'right', 'top'])
    expect((await lookAt(boss, id, 'C1'))['alignment']).toMatchObject({ wrap: false })

    await toCell(page, 'C1')
    const code = page.getByLabel('Format code')
    const shows = async (written: string, shown: string) => {
      await code.fill(written)
      await code.press('Enter')
      await until(() => shownIn(boss, id, 'Sheet1!C1'), [[shown]])
      expect(await cellsOf(boss, id, 'Sheet1!C1')).toEqual([[-1234.5]])
      await until(() => page.getByLabel('How the cell looks').innerText(), shown)
      await saved(page)
    }
    await shows('#,##0;[Red](#,##0)', '(1,235)')
    await shows('"$"#,##0.00', '-$1,234.50')
    await undo(page)
    await until(() => shownIn(boss, id, 'Sheet1!C1'), [['(1,235)']])
    await page.reload()
    await opened(page)
    expect(await alignment()).toEqual(centred)
    expect(await shownIn(boss, id, 'Sheet1!C1')).toEqual([['(1,235)']])
  } finally {
    await site.close()
  }
}, 120_000)

it('S07 turns a narrow heading and stacks its letters on screen, in a fitted row and after reopening [cap:SH-13]', async () => {
  const site = await Site.open()
  try {
    const { boss, shared } = await site.found()
    const id = await sheetWith(boss, 'Headings', [['Quarterly forecast', 'Stacked']], shared)
    const { page } = await site.as(boss, '/files/' + id)
    await opened(page)
    const grid = page.locator('.ao-grid-scroll')
    const height = async () => {
      await grid.click({ button: 'right', position: { x: 15, y: 29 } })
      await page.getByRole('menuitem', { name: 'Set the size', exact: true }).click()
      const dialog = page.getByRole('dialog', { name: 'Size' }),
        points = Number(await dialog.getByLabel('Points').inputValue())
      await dialog.getByRole('button', { name: 'Cancel' }).click()
      return points
    }
    const flat = await height()
    await toCell(page, 'A1')
    await page.keyboard.press('ControlOrMeta+1')
    const turn = page.getByLabel('Turn, in degrees')
    await turn.fill('90')
    await turn.press('Enter')
    const angle = async (cell: string) =>
      Schema.decodeUnknownSync(Schema.Struct({ turn: Schema.Finite }))((await lookAt(boss, id, cell))['alignment']).turn
    await until(() => angle('A1'), 90)
    await saved(page)
    const tall = await height()
    expect(tall).toBeGreaterThan(flat * 3)
    await toCell(page, 'A1')
    await turn.fill('-45')
    await turn.press('Enter')
    await until(() => angle('A1'), 135)
    await saved(page)
    expect(await height()).toBeLessThan(tall)
    await toCell(page, 'B1')
    await page.getByLabel('Stack the letters').check()
    await until(() => angle('B1'), 255)
    await saved(page)
    expect(await height()).toBeGreaterThan(flat * 3)
    await undo(page)
    await until(() => angle('B1'), 0)
    await redo(page)
    await until(() => angle('B1'), 255)
    await page.reload()
    await opened(page)
    expect([await angle('A1'), await angle('B1')]).toEqual([135, 255])
    expect(await height()).toBeGreaterThan(flat * 3)
  } finally {
    await site.close()
  }
}, 120_000)
