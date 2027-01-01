import { unpackFiles } from '@office/ooxml'
import type { Page } from 'playwright-core'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { given, sheetWith } from '../server/changed-in-office.ts'
import type { Caller } from '../server/test-office.ts'
import { cellsOf, saved, toCell, until } from './hands.ts'
import { Site } from './site.ts'

const opened = async (page: Page) => {
  await page.getByRole('grid').waitFor()
  await saved(page)
}
const choose = async (page: Page, menu: string, item: string) => {
  await page.getByRole('button', { name: menu, exact: true }).click()
  await page.getByRole('menuitem', { name: item, exact: true }).click()
}
const undo = async (page: Page) => {
  await page.getByRole('button', { name: /^Undo \(/ }).click()
  await saved(page)
}
const redo = async (page: Page) => {
  await page.getByRole('button', { name: /^Redo \(/ }).click()
  await saved(page)
}
const type = async (page: Page, at: string, text: string) => {
  await toCell(page, at)
  await page.keyboard.type(text)
  await page.keyboard.press('Enter')
  await saved(page)
}
const drawingXml = async (who: Caller, id: string) =>
  new TextDecoder().decode(unpackFiles(await given(who, id)).get('xl/drawings/drawing1.xml'))
const logo = {
  name: 'Pear.png',
  mimeType: 'image/png',
  buffer: Buffer.from(
    'iVBORw0KGgoAAAANSUhEUgAAAAQAAAACCAIAAADwyuo0AAAAEElEQVR4nGO4ISICRwzIHABuOggBlggyWgAAAABJRU5ErkJggg==',
    'base64',
  ),
}
const redIn = async (page: Page, box: Readonly<Record<'x' | 'y' | 'width' | 'height', number>>) => {
  const shot = await page.screenshot({ clip: box })
  return page.evaluate(
    async (bytes) => {
      const image = await createImageBitmap(new Blob([new Uint8Array(bytes)])),
        canvas = new OffscreenCanvas(image.width, image.height),
        paint = canvas.getContext('2d')
      paint?.drawImage(image, 0, 0)
      const { data = new Uint8ClampedArray() } = paint?.getImageData(0, 0, image.width, image.height) ?? {}
      let red = 0
      for (let i = 0; i < data.length; i += 4) if ((data[i] ?? 0) > 150 && (data[i + 1] ?? 255) < 90) red++
      return red / (data.length / 4)
    },
    [...shot],
  )
}
const shownIn = async (who: Caller, id: string, place: string) =>
  Schema.decodeUnknownSync(
    Schema.Struct({
      cells: Schema.Array(
        Schema.Array(Schema.Struct({ value: Schema.optional(Schema.Unknown), error: Schema.optional(Schema.String) })),
      ),
    }),
  )(await who.read(id, { place })).cells.map((row) => row.map(({ value, error }) => error ?? value ?? null))
const near = (value: number): unknown => expect.closeTo(value, 6)

it('N05 types totals over mixed cells, returns on cash flows and unit conversions and shows their errors [cap:SH-31] [cap:SH-42] [cap:SH-43]', async () => {
  const site = await Site.open()
  try {
    const { boss, shared } = await site.found()
    const id = await sheetWith(boss, 'Model', [], shared)
    await boss.edit(id, [
      {
        edit: 'setCells',
        at: 'Sheet1!A1',
        values: [[10], [null], [{ kind: 'text', text: '5' }], ['North'], [20], [true], [0]],
      },
      { edit: 'setCells', at: 'Sheet1!B1', values: [[-1000], [300], [420], [680]] },
      { edit: 'setCells', at: 'Sheet1!C1', values: [[100], ['3+4i']] },
    ])
    const { page } = await site.as(boss, '/files/' + id)
    await opened(page)
    const typed: readonly (readonly [string, string, unknown])[] = [
      ['E1', '=AVERAGE(A1:A7)', 10],
      ['E2', '=COUNT(A1:A7)', 3],
      ['E3', '=COUNTA(A1:A7)', 6],
      ['F1', '=NPV(10%,B2:B4)+B1', near(130.728775)],
      ['F2', '=IRR(B1:B4)', near(0.163406)],
      ['F3', '=PMT(1%,12,-1000)', near(88.848789)],
      ['G1', '=CONVERT(C1,"C","F")', near(212)],
      ['G2', '=IMABS(C2)', 5],
      ['G3', '=CONVERT(1,"m","kg")', '#N/A'],
    ]
    for (const [at, formula] of typed) await type(page, at, formula)
    const results = ['E', 'F', 'G'].map((column) =>
      typed.filter(([at]) => at.startsWith(column)).map(([, , is]) => [is]),
    )
    const all = async () =>
      Promise.all(['E', 'F', 'G'].map(async (column) => shownIn(boss, id, `Sheet1!${column}1:${column}3`)))
    await until(all, results)
    await type(page, 'A2', '30')
    await until(() => cellsOf(boss, id, 'Sheet1!E1:E3'), [[15], [4], [7]])
    await type(page, 'B1', '-900')
    await until(() => cellsOf(boss, id, 'Sheet1!F1'), [[near(230.728775)]])
    await undo(page)
    await until(() => cellsOf(boss, id, 'Sheet1!F1'), [[near(130.728775)]])
    await redo(page)
    await until(() => cellsOf(boss, id, 'Sheet1!F1'), [[near(230.728775)]])
    await toCell(page, 'G3')
    expect(await page.locator('.ao-formula-bar').innerText()).toContain('=CONVERT(1,"m","kg")')
    await page.reload()
    await opened(page)
    expect(await shownIn(boss, id, 'Sheet1!G1:G3')).toEqual([[near(212)], [5], ['#N/A']])
  } finally {
    await site.close()
  }
}, 120_000)

it('S28 adds two shapes, writes in one, connects them and keeps the line attached after undo and redo [cap:SH-15]', async () => {
  const site = await Site.open({
    announced: {
      announced: {
        'edit spreadsheet addShape': '2026-12-20',
        'edit spreadsheet placeOnSheet': '2026-12-20',
      },
      able: {},
    },
  })
  try {
    const { boss, shared } = await site.found()
    const id = await sheetWith(boss, 'Flow', [['Steps']], shared)
    const { page } = await site.as(boss, '/files/' + id, { width: 1550, height: 920 })
    await opened(page)
    await toCell(page, 'B3')
    await choose(page, 'Shapes', 'Rectangle')
    await saved(page)
    await toCell(page, 'F9')
    await choose(page, 'Shapes', 'Ellipse')
    await saved(page)
    const names = async () =>
      [...(await drawingXml(boss, id)).matchAll(/<xdr:cNvPr\b[^>]*\bname="([^"]*)"/g)].map(([, name]) => name)
    const [first, second] = await names()
    if (first === undefined || second === undefined) throw new Error('The shapes were not saved')
    const grid = await page.locator('.ao-grid-scroll').boundingBox()
    if (grid === null) throw new Error('The grid is not visible')
    await page.mouse.click(grid.x + 34 + 64 + 20, grid.y + 22 + 40 + 10)
    await page.keyboard.press('Enter')
    await page.getByRole('textbox', { name: 'Shape text' }).fill('Open')
    await page.getByRole('button', { name: 'Apply text', exact: true }).click()
    await until(async () => /<a:t>Open</.test(await drawingXml(boss, id)), true)
    await saved(page)
    await choose(page, 'Connect to', second)
    const attached = async () =>
      [...(await drawingXml(boss, id)).matchAll(/<a:(stCxn|endCxn)\b/g)].map(([, end]) => end)
    await until(attached, ['stCxn', 'endCxn'])
    await saved(page)
    await undo(page)
    await until(attached, [])
    await redo(page)
    await until(attached, ['stCxn', 'endCxn'])
    await page.reload()
    await opened(page)
    expect((await names()).slice(0, 2)).toEqual([first, second])
  } finally {
    await site.close()
  }
}, 120_000)

it('S28 puts a picture inside a cell, draws it there, copies it with the cell and clears it [cap:SH-14]', async () => {
  const site = await Site.open({
    announced: { announced: { 'edit spreadsheet addPicture': '2026-12-20' }, able: {} },
  })
  try {
    const { boss, shared } = await site.found()
    const id = await sheetWith(boss, 'Products', [['Pear'], ['Apple']], shared)
    await boss.edit(id, [
      { edit: 'setSize', columns: 'Sheet1!A:B', size: 60 },
      { edit: 'setSize', rows: 'Sheet1!1:2', size: 30 },
    ])
    const { page } = await site.as(boss, '/files/' + id, { width: 1550, height: 920 })
    await opened(page)
    const grid = await page.locator('.ao-grid-scroll').boundingBox()
    if (grid === null) throw new Error('The grid is not visible')
    const cellB = (row: number) => ({
      x: grid.x + 34 + 80 + 10,
      y: grid.y + 22 + 40 * (row - 1) + 6,
      width: 60,
      height: 28,
    })
    const picturesIn = async () =>
      Schema.decodeUnknownSync(
        Schema.Struct({
          cells: Schema.Array(
            Schema.Array(Schema.Struct({ picture: Schema.optional(Schema.Struct({ description: Schema.String })) })),
          ),
        }),
      )(await boss.read(id, { place: 'Sheet1!B1:B2' })).cells.map(([cell]) => cell?.picture !== undefined)
    await toCell(page, 'B1')
    await page.getByLabel('Add picture in cell', { exact: true }).setInputFiles(logo)
    await until(picturesIn, [true, false])
    await saved(page)
    await toCell(page, 'E5')
    await until(async () => (await redIn(page, cellB(1))) > 0.5, true)
    expect(await redIn(page, cellB(2))).toBeLessThan(0.05)
    await toCell(page, 'B1')
    await page.keyboard.press('ControlOrMeta+c')
    await toCell(page, 'B2')
    await page.keyboard.press('ControlOrMeta+v')
    await until(picturesIn, [true, true])
    await saved(page)
    await toCell(page, 'B1')
    await page.keyboard.press('Delete')
    await until(picturesIn, [false, true])
    await saved(page)
    await toCell(page, 'E5')
    await until(async () => (await redIn(page, cellB(2))) > 0.5, true)
    expect(await redIn(page, cellB(1))).toBeLessThan(0.05)
    await undo(page)
    await until(picturesIn, [true, true])
    await redo(page)
    await until(picturesIn, [false, true])
    await page.reload()
    await opened(page)
    await until(async () => (await redIn(page, cellB(2))) > 0.5, true)
  } finally {
    await site.close()
  }
}, 120_000)
