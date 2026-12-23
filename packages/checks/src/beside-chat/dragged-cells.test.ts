import { OfficePackage } from '@office/ooxml'
import type { Page } from 'playwright-core'
import { expect, it } from 'vitest'
import { given, sheetWith } from '../server/changed-in-office.ts'
import { cellsOf, saved, toCell, until } from './hands.ts'
import { Site } from './site.ts'

interface Point {
  readonly x: number
  readonly y: number
}
const press = async (page: Page, name: RegExp) => {
  await page.getByRole('button', { name }).click()
  await saved(page)
}
const undo = (page: Page) => press(page, /^Undo \(/),
  redo = (page: Page) => press(page, /^Redo \(/)

it('S04 moves, copies and widens cells by dragging with a mouse, keeps formulas right and undoes each step [cap:CMD-SPREADSHEET-MOVE-CELLS] [cap:CMD-SPREADSHEET-COPY-CELLS] [cap:CMD-SPREADSHEET-SET-SIZE]', async () => {
  const site = await Site.open()
  try {
    const { boss, shared } = await site.found()
    const id = await sheetWith(
      boss,
      'Dragging',
      [
        [3, '=A1*2'],
        [4, '=A2*2'],
        ['=A1+A2', null],
      ],
      shared,
    )
    const { page } = await site.as(boss, '/files/' + id)
    await page.getByRole('grid').waitFor()
    await saved(page)
    const grid = await page.locator('.ao-grid-scroll').boundingBox()
    if (grid === null) throw new Error('The grid is not visible')
    const edge = { x: grid.x + 34 + 32, y: grid.y + 22 + 40 },
      far = { x: edge.x + 128, y: edge.y + 60 },
      cells = () => cellsOf(boss, id, 'Sheet1!A1:C5'),
      empty = [null, null, null]
    const drag = async (from: Point, to: Point) => {
      await page.mouse.move(from.x, from.y)
      await page.mouse.down()
      await page.mouse.move((from.x + to.x) / 2, (from.y + to.y) / 2, { steps: 4 })
      await page.mouse.move(to.x, to.y, { steps: 4 })
      await page.mouse.up()
      await saved(page)
    }
    const start = [[3, 6, null], [4, 8, null], [7, null, null], empty, empty]
    await toCell(page, 'A1:A2')
    await drag(edge, far)
    const moved = [
      [null, 6, null],
      [null, 8, null],
      [7, null, null],
      [null, null, 3],
      [null, null, 4],
    ]
    await until(cells, moved)
    await undo(page)
    await until(cells, start)
    await redo(page)
    await until(cells, moved)
    await undo(page)
    await until(cells, start)
    await toCell(page, 'A1:A2')
    await page.keyboard.down('Alt')
    await drag(edge, far)
    await page.keyboard.up('Alt')
    await until(cells, [...start.slice(0, 3), [null, null, 3], [null, null, 4]])
    await undo(page)
    await until(cells, start)
    const line = { x: grid.x + 34 + 64, y: grid.y + 10 }
    await drag(line, { x: line.x + 60, y: line.y })
    await toCell(page, 'A1')
    await page.mouse.click(line.x + 40, grid.y + 22 + 10)
    await saved(page)
    expect(await page.getByRole('textbox', { name: 'Cell A1', exact: true }).count()).toBe(1)
  } finally {
    await site.close()
  }
}, 120_000)

it('S28 fills down with a double click on the corner and moves a shape by dragging it [cap:SH-08] [cap:SH-15]', async () => {
  const site = await Site.open({
    announced: { announced: { 'edit spreadsheet addShape': '2026-12-20' }, able: {} },
  })
  try {
    const { boss, shared } = await site.found()
    const id = await sheetWith(boss, 'Filling', [[1, '=A1*2'], [2], [3], [4]], shared)
    const { page } = await site.as(boss, '/files/' + id)
    await page.getByRole('grid').waitFor()
    await saved(page)
    const grid = await page.locator('.ao-grid-scroll').boundingBox()
    if (grid === null) throw new Error('The grid is not visible')
    const doubled = () => cellsOf(boss, id, 'Sheet1!B1:B5')
    await toCell(page, 'B1')
    await page.mouse.dblclick(grid.x + 34 + 128, grid.y + 22 + 20)
    await until(doubled, [[2], [4], [6], [8], [null]])
    await undo(page)
    await until(doubled, [[2], [null], [null], [null], [null]])
    await toCell(page, 'D3')
    await page.getByRole('button', { name: 'Shapes', exact: true }).click()
    await page.getByRole('menuitem', { name: 'Rectangle', exact: true }).click()
    await saved(page)
    const corner = async () => {
      const xml = OfficePackage.open(await given(boss, id)).text('xl/drawings/drawing1.xml') ?? '',
        found = /<xdr:from><xdr:col>(\d+)<\/xdr:col>.*?<xdr:row>(\d+)<\/xdr:row>/s.exec(xml)
      return [Number(found?.[1]), Number(found?.[2])]
    }
    await until(corner, [3, 2])
    const inShape = { x: grid.x + 34 + 192 + 20, y: grid.y + 22 + 40 + 12 }
    await page.mouse.move(inShape.x, inShape.y)
    await page.mouse.down()
    await page.mouse.move(inShape.x + 128, inShape.y + 40, { steps: 8 })
    await page.mouse.up()
    await saved(page)
    await until(corner, [5, 4])
    await undo(page)
    await until(corner, [3, 2])
    expect(await cellsOf(boss, id, 'Sheet1!A1:A4')).toEqual([[1], [2], [3], [4]])
  } finally {
    await site.close()
  }
}, 120_000)
