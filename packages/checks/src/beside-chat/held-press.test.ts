import type { Page } from 'playwright-core'
import { expect, it } from 'vitest'
import { sheetWith } from '../server/changed-in-office.ts'
import { idIn } from '../server/test-office.ts'
import { cellsOf, saved, toCell, until } from './hands.ts'
import { Site } from './site.ts'

interface Point {
  readonly x: number
  readonly y: number
}
type Pressing = (page: Page, at: Point) => Promise<void>
const held = 400
const mouse: Pressing = async (page, at) => {
  await page.mouse.click(at.x, at.y, { delay: held })
}
const pen: Pressing = async (page, at) => {
  const wire = await page.context().newCDPSession(page),
    send = (type: 'mousePressed' | 'mouseReleased') =>
      wire.send('Input.dispatchMouseEvent', { type, ...at, button: 'left', clickCount: 1, pointerType: 'pen' })
  await send('mousePressed')
  await page.waitForTimeout(held)
  await send('mouseReleased')
}
const finger: Pressing = async (page, at) => {
  const wire = await page.context().newCDPSession(page)
  await wire.send('Input.dispatchTouchEvent', { type: 'touchStart', touchPoints: [at] })
  await page.waitForTimeout(held / 4)
  await wire.send('Input.dispatchTouchEvent', { type: 'touchEnd', touchPoints: [] })
}
const inside = async (page: Page, place: string, by: Point): Promise<Point> => {
  const box = await page.locator(place).first().boundingBox()
  if (box === null) throw new Error('Nothing at ' + place)
  return { x: box.x + by.x, y: box.y + by.y }
}
const grid = '.ao-grid-scroll',
  arrowOfA1 = { x: 88, y: 32 },
  arrowOfB1 = { x: 152, y: 32 },
  choicesOfC2 = { x: 237, y: 52 },
  emptyCell = { x: 300, y: 150 }
const undo = async (page: Page) => {
  await page.getByRole('button', { name: /^Undo \(/ }).click()
  await saved(page)
}

it('S13 filters by one value after a held press on the arrow of a heading, with a mouse, a pen and a finger [cap:SH-20]', async () => {
  const site = await Site.open()
  try {
    const { boss, shared } = await site.found()
    const id = await sheetWith(
      boss,
      'Regions',
      [
        ['Region', 'Sales'],
        ['North', 5],
        ['South', 7],
        ['East', 9],
        ['North', 11],
      ],
      shared,
    )
    await boss.edit(id, [
      { edit: 'setCells', at: 'Sheet1!E1', values: [['=SUBTOTAL(103,A2:A5)', '=SUBTOTAL(109,B2:B5)']] },
    ])
    const shown = () => cellsOf(boss, id, 'Sheet1!E1:F1')
    const { page } = await site.as(boss, '/files/' + id)
    await page.getByRole('grid').waitFor()
    await saved(page)
    await toCell(page, 'A1')
    await page.getByRole('button', { name: 'Data', exact: true }).click()
    await page.getByRole('menuitem', { name: /^Filter/ }).click()
    await saved(page)
    const arrow = await inside(page, grid, arrowOfA1),
      menu = page.getByRole('dialog', { name: 'Filter' })
    for (const press of [mouse, pen, finger]) {
      await press(page, arrow)
      await menu.getByRole('checkbox', { name: 'South', exact: true }).waitFor({ timeout: 5_000 })
      await menu.getByText('South', { exact: true }).click()
      await menu.getByText('East', { exact: true }).click()
      await menu.getByRole('button', { name: 'Apply', exact: true }).click()
      await until(shown, [[2, 16]])
      await undo(page)
      await until(shown, [[4, 32]])
    }
    await mouse(page, arrow)
    await menu.getByRole('checkbox', { name: 'South', exact: true }).waitFor({ timeout: 5_000 })
    await mouse(page, await inside(page, grid, arrowOfB1))
    await menu.getByRole('checkbox', { name: '7', exact: true }).waitFor({ timeout: 5_000 })
    await page.keyboard.press('Escape')
    await menu.waitFor({ state: 'detached', timeout: 5_000 })
    await page.mouse.move(arrow.x, arrow.y)
    await page.mouse.down()
    await page.mouse.move(arrow.x + 200, arrow.y + 90, { steps: 4 })
    await page.mouse.up()
    expect(await menu.count()).toBe(0)
  } finally {
    await site.close()
  }
}, 120_000)

it('S25 chooses a value from the list of a cell after a held press on its arrow, with a mouse, a pen and a finger [cap:SH-24]', async () => {
  const site = await Site.open()
  try {
    const { boss, shared } = await site.found()
    const id = await sheetWith(
      boss,
      'Kinds',
      [
        ['Item', 'Price', 'Kind'],
        ['Pen', 2, null],
      ],
      shared,
    )
    await boss.edit(id, [
      { edit: 'setInputRule', range: 'Sheet1!C2', rule: { allow: 'list', from: ['Actual', 'Forecast', 'Plan'] } },
    ])
    const { page } = await site.as(boss, '/files/' + id)
    await page.getByRole('grid').waitFor()
    await toCell(page, 'C2')
    const arrow = await inside(page, grid, choicesOfC2)
    for (const [press, value] of [
      [mouse, 'Forecast'],
      [pen, 'Actual'],
      [finger, 'Plan'],
    ] as const) {
      await press(page, arrow)
      await page.getByRole('menuitem', { name: value, exact: true }).click({ timeout: 5_000 })
      await until(() => cellsOf(boss, id, 'Sheet1!C2'), [[value]])
    }
    expect(await cellsOf(boss, id, 'Sheet1!C2')).toEqual([['Plan']])
  } finally {
    await site.close()
  }
}, 120_000)

it('E02 keeps the menu of a held right press open in a sheet, a document and a deck [cap:WORK-K4]', async () => {
  const site = await Site.open()
  try {
    const { boss, shared } = await site.found()
    const made = async (type: string, title: string) => idIn(await boss.do('create', { type, title, in: shared }))
    const files = [
      [await sheetWith(boss, 'Cells', [['One']], shared), grid, emptyCell],
      [await made('document', 'Words'), '.ao-doc-scroll', { x: 400, y: 200 }],
      [await made('deck', 'Slides'), '.ao-slide-scroll', { x: 300, y: 200 }],
    ] as const
    const open: (readonly [string, number, number])[] = []
    for (const [id, place, by] of files) {
      const { page, context } = await site.as(boss, '/files/' + id)
      await page.locator(place).first().waitFor()
      await saved(page)
      const first = page.getByRole('button', { name: 'Add the first slide' })
      if (place === '.ao-slide-scroll') {
        await first.click()
        await first.waitFor({ state: 'detached' })
        await saved(page)
      }
      const at = await inside(page, place, by)
      await page.mouse.move(at.x, at.y)
      await page.mouse.down({ button: 'right' })
      await page.waitForTimeout(held)
      const during = await page.getByRole('menu').count()
      await page.mouse.up({ button: 'right' })
      await page.waitForTimeout(held)
      open.push([place, during, await page.getByRole('menu').count()])
      await context.close()
    }
    expect(open).toEqual(files.map(([, place]) => [place, 1, 1]))
  } finally {
    await site.close()
  }
}, 120_000)
