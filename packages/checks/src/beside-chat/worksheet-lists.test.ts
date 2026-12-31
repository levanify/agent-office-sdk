import type { Page } from 'playwright-core'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { sheetWith } from '../server/changed-in-office.ts'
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
const formulasOf = async (who: Caller, id: string, place: string) =>
  Schema.decodeUnknownSync(
    Schema.Struct({ cells: Schema.Array(Schema.Array(Schema.Struct({ formula: Schema.optional(Schema.String) }))) }),
  )(await who.read(id, { place })).cells.map((row) => row.map((cell) => cell.formula ?? null))

it('S01 S03 removes rows with the same calculated key, splits beside a full cell and cleans spaces from the Data menu [cap:SH-26] [cap:SH-27] [cap:SH-28]', async () => {
  const site = await Site.open({
    announced: {
      announced: {
        'edit spreadsheet splitText': '2026-12-20',
        'edit spreadsheet deleteRows': '2026-12-20',
        'edit spreadsheet clearCells': '2026-12-20',
        'edit spreadsheet setCells': '2026-12-20',
      },
      able: {},
    },
  })
  try {
    const { boss, shared } = await site.found()
    const people = [
      ['Code', 'Owner'],
      ['=1+1', 'First'],
      [2, 'Repeat'],
      ['="2"', 'Text'],
    ]
    const id = await sheetWith(boss, 'Lists', people, shared)
    await boss.edit(id, [
      { edit: 'setCells', at: 'Sheet1!E1', values: [['"Lee, Mae",009', 'Kept']] },
      { edit: 'setCells', at: 'Sheet1!K10', values: [['  North   East '], ['=" a "'], ['South']] },
    ])
    const { page } = await site.as(boss, '/files/' + id)
    await opened(page)

    await toCell(page, 'A1:B4')
    await choose(page, 'Data', 'Remove duplicates')
    const dialog = page.getByRole('dialog', { name: 'Remove duplicates in A1:B4' })
    await dialog.getByLabel('Key columns (letters separated by commas)').fill('A')
    await dialog.getByText('1 whole rows will be deleted, including any hidden matches.').waitFor()
    expect(await dialog.getByRole('row').last().getByRole('cell').allTextContents()).toEqual(['3', '2'])
    await dialog.getByRole('button', { name: 'Delete duplicate rows' }).click()
    const left = [['First'], ['Text'], [null]]
    await until(() => cellsOf(boss, id, 'Sheet1!B2:B4'), left)
    await saved(page)
    await undo(page)
    await until(() => cellsOf(boss, id, 'Sheet1!B2:B4'), [['First'], ['Repeat'], ['Text']])

    await toCell(page, 'E1')
    await choose(page, 'Data', 'Split text into columns')
    const split = page.getByRole('dialog', { name: 'Split E1 into columns' })
    expect(await split.getByRole('button', { name: 'Split', exact: true }).isDisabled()).toBe(true)
    await split.getByRole('cell', { name: 'Occupied' }).waitFor()
    await split.getByLabel('Destination cell (blank for in place)').fill('G1')
    await split.getByRole('button', { name: 'Split', exact: true }).click()
    await until(() => cellsOf(boss, id, 'Sheet1!E1:H1'), [['"Lee, Mae",009', 'Kept', 'Lee, Mae', '009']])
    await saved(page)

    await toCell(page, 'K10:K12')
    await choose(page, 'Data', 'Clean up spaces')
    const clean = [['North East'], [' a '], ['South']]
    await until(() => cellsOf(boss, id, 'Sheet1!K10:K12'), clean)
    await saved(page)
    await undo(page)
    await until(() => cellsOf(boss, id, 'Sheet1!K10'), [['  North   East ']])
    await redo(page)
    await until(() => cellsOf(boss, id, 'Sheet1!K10:K12'), clean)
    await page.reload()
    await opened(page)
    expect(await cellsOf(boss, id, 'Sheet1!K10:K12')).toEqual(clean)
    expect(await cellsOf(boss, id, 'Sheet1!G1:H1')).toEqual([['Lee, Mae', '009']])
  } finally {
    await site.close()
  }
}, 120_000)

it('S11 makes a table, carries its formulas to a typed row, renames a heading and adds a total row [cap:SH-29] [cap:SH-30]', async () => {
  const site = await Site.open()
  try {
    const { boss, shared } = await site.found()
    const id = await sheetWith(
      boss,
      'Orders',
      [
        ['Item', 'Qty', 'Price', 'Total'],
        ['Tea', 3, 2],
        ['Rice', 5, 4],
      ],
      shared,
    )
    const { page } = await site.as(boss, '/files/' + id, { width: 1550, height: 920 })
    await opened(page)
    await toCell(page, 'A1:D3')
    await page.keyboard.press('Control+t')
    const make = page.getByRole('button', { name: 'Make it', exact: true })
    if ((await make.count()) === 0) await page.getByRole('button', { name: 'Make a table of these cells' }).click()
    await page.getByRole('textbox', { name: 'Name', exact: true }).fill('Orders')
    await make.click()
    await saved(page)
    await type(page, 'D2', '=[@Qty]*[@Price]')
    await type(page, 'D3', '=[@Qty]*[@Price]')
    await type(page, 'G1', '=SUM(Orders[Total])')
    await type(page, 'A4', 'Oil')
    await until(() => formulasOf(boss, id, 'Sheet1!D4'), [['=[@Qty]*[@Price]']])
    await type(page, 'B4', '7')
    await type(page, 'C4', '10')
    await until(() => cellsOf(boss, id, 'Sheet1!D2:D4'), [[6], [20], [70]])
    await until(() => cellsOf(boss, id, 'Sheet1!G1'), [[96]])
    await type(page, 'C1', 'Unit price')
    const renamed = '=[@Qty]*[@[Unit price]]'
    await until(() => formulasOf(boss, id, 'Sheet1!D2:D4'), [[renamed], [renamed], [renamed]])
    await undo(page)
    await until(() => formulasOf(boss, id, 'Sheet1!D4'), [['=[@Qty]*[@Price]']])
    await redo(page)
    await until(() => formulasOf(boss, id, 'Sheet1!D4'), [[renamed]])
    await toCell(page, 'A2')
    await page.getByLabel('Show a total row').check()
    await saved(page)
    await page.getByRole('combobox', { name: 'Total', exact: true }).selectOption({ label: 'Sum' })
    await until(() => cellsOf(boss, id, 'Sheet1!D5'), [[96]])
    await page.getByLabel('Striped columns').check()
    await saved(page)
    await page.reload()
    await opened(page)
    expect(await cellsOf(boss, id, 'Sheet1!D2:D5')).toEqual([[6], [20], [70], [96]])
    await toCell(page, 'A2')
    await page.keyboard.press('Control+t')
    expect(await page.getByLabel('Striped columns').isChecked()).toBe(true)
    expect(await page.getByLabel('Cells, without the total row').inputValue()).toContain('A1:D4')
  } finally {
    await site.close()
  }
}, 120_000)
