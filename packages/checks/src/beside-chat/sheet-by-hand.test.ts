import type { Page } from 'playwright-core'
import { expect, it } from 'vitest'
import { idIn, joins, type Caller } from '../server/test-office.ts'
import { cellsOf, saved, toCell, until } from './hands.ts'
import { Site } from './site.ts'

const menu = async (page: Page, of: string, item: string | RegExp) => {
  await page.getByRole('button', { name: of, exact: true }).click()
  await page.getByRole('menuitem', { name: item }).first().click()
}
const frameOf = async (page: Page, column: number, row: number) => {
  const grid = await page.locator('.ao-grid').boundingBox()
  if (grid === null) throw new Error('There is no grid')
  return { x: grid.x + 34 + 64 * column, y: grid.y + 22 + 20 * row, width: 64, height: 20 }
}
const opened = async (
  values: readonly (readonly unknown[])[],
  work: (page: Page, id: string, boss: Caller, reads: () => Promise<Page>) => Promise<void>,
) => {
  const site = await Site.open()
  try {
    const team = await site.found()
    const { boss, shared } = team
    const id = idIn(await boss.do('create', { type: 'spreadsheet', title: 'By hand', in: shared }))
    await boss.edit(id, [{ edit: 'setCells', at: 'Sheet1!A1', values }])
    const { page } = await site.as(boss, '/files/' + id, { width: 1440, height: 900 })
    await page.getByRole('grid').waitFor()
    await work(page, id, boss, async () => {
      const viewer = await joins(site.office, team, 'reader', 'viewer')
      const other = await site.as(viewer, '/files/' + id, { width: 1440, height: 900 })
      await other.page.getByRole('grid').waitFor()
      return other.page
    })
  } finally {
    await site.close()
  }
}

it('S13 filters a column of dates from a date that a person types, in the shared filter and in a personal one [cap:SH-20] [cap:SH-22]', async () => {
  const days = [
    ['Day', 'Points'],
    ['=DATE(2026,1,5)', 1],
    ['=DATE(2026,2,5)', 2],
    ['=DATE(2026,3,5)', 3],
  ]
  await opened(days, async (page, id, boss) => {
    await boss.edit(id, [{ edit: 'setStyle', range: 'Sheet1!A2:A4', numberFormat: 'm/d/yyyy' }])
    const shown = async () => (await cellsOf(boss, id, 'Sheet1!D1:D1'))[0]
    await toCell(page, 'D1')
    await page.keyboard.type('=SUBTOTAL(109,B2:B4)')
    await page.keyboard.press('Enter')
    await until(shown, [6])
    await toCell(page, 'A1:B4')
    await menu(page, 'Data', /^Personal filters$/)
    const personal = page.getByRole('dialog', { name: 'Personal filters' })
    await personal.getByLabel('Comparison').selectOption({ label: 'At least' })
    for (const typed of ['2026-02-01', '2/1/26']) {
      await personal.getByLabel('Show this value').fill(typed)
      await personal.getByText('2 matching rows', { exact: true }).waitFor({ timeout: 8_000 })
    }
    await personal.getByRole('button', { name: 'Cancel', exact: true }).click()

    await toCell(page, 'A1:B4')
    await menu(page, 'Data', /^Filter\b/)
    const head = await frameOf(page, 0, 0)
    const open = () => page.mouse.click(head.x + head.width - 9, head.y + 10)
    await open()
    const filter = page.getByRole('dialog', { name: 'Filter', exact: true })
    await filter.getByLabel('Show', { exact: false }).first().selectOption({ label: 'Values that fit a rule' })
    await filter
      .getByRole('combobox', { name: 'The value', exact: true })
      .first()
      .selectOption({ label: 'Is at least' })
    await filter.getByRole('textbox', { name: 'What', exact: true }).first().fill('2/1/26')
    await filter.getByRole('button', { name: 'Apply', exact: true }).click()
    await saved(page)
    await until(shown, [5])
    await open()
    expect(await filter.getByRole('textbox', { name: 'What', exact: true }).first().inputValue()).toMatch(
      /2\/1\/2026|2026-02-01/,
    )
  })
}, 180_000)

it('S25 draws a checkbox in the cell and turns it with a click and the space bar while the grid stays where it is [cap:SH-25]', async () => {
  await opened([['Done', '=COUNTIF(A2:A4,"Yes")'], ['No'], [null], ['=1+1']], async (page, id, boss) => {
    await boss.edit(id, [
      { edit: 'setInputRule', range: 'Sheet1!A2:A4', rule: { allow: 'checkbox', checked: 'Yes', unchecked: 'No' } },
    ])
    const now = () => cellsOf(boss, id, 'Sheet1!A2:A4')
    const count = () => cellsOf(boss, id, 'Sheet1!B1')
    await toCell(page, 'D8')
    const place = async () => (await page.locator('.ao-grid').boundingBox())?.y
    const before = await place()
    const box = await frameOf(page, 0, 1)
    await page.mouse.click(box.x + box.width - 10, box.y + 10)
    await until(now, [['Yes'], [null], [2]], 12)
    expect(await place()).toBe(before)
    await page.getByRole('checkbox', { name: 'Yes', exact: true }).waitFor()
    await page.keyboard.press('Space')
    await until(now, [['No'], [null], [2]], 12)
    await page.keyboard.press('ControlOrMeta+z')
    await until(count, [[1]], 12)
    await toCell(page, 'A3')
    await page.keyboard.press('Space')
    await until(now, [['Yes'], ['Yes'], [2]], 12)
    await until(count, [[2]], 12)
    await page.keyboard.press('ControlOrMeta+z')
    await until(now, [['Yes'], [null], [2]], 12)
  })
}, 180_000)

it('S25 leaves a checkbox alone for a reader, on a protected sheet and where a formula decides it [cap:SH-25]', async () => {
  await opened([['Done'], ['No'], ['=IF(1=1,"Yes","No")'], ['No']], async (page, id, boss, reads) => {
    await boss.edit(id, [
      { edit: 'setInputRule', range: 'Sheet1!A2:A4', rule: { allow: 'checkbox', checked: 'Yes', unchecked: 'No' } },
    ])
    const tries = async (on: Page, row: number) => {
      const box = await frameOf(on, 0, row)
      await on.mouse.click(box.x + box.width - 10, box.y + 10)
      await toCell(on, 'A' + (row + 1))
      await on.keyboard.press('Space')
      await on.keyboard.press('Escape')
      await on.keyboard.press('Escape')
    }
    const revision = async () => (await boss.read(id))['revision']
    const reader = await reads()
    await page.getByRole('gridcell', { name: 'Done', exact: true }).waitFor()
    const before = await revision()
    await tries(reader, 1)
    await tries(page, 2)
    await saved(page)
    expect(await revision()).toBe(before)
    await boss.edit(id, [{ edit: 'protectSheet', sheet: 'Sheet1', on: true, allowed: ['selectLockedCells'] }])
    await page.reload()
    await page.getByRole('grid').waitFor()
    const locked = await revision()
    await tries(page, 3)
    await saved(page)
    expect(await revision()).toBe(locked)
    expect(await cellsOf(boss, id, 'Sheet1!A2:A4')).toEqual([['No'], ['Yes'], ['No']])
  })
}, 180_000)

it('S06 keeps the format of a cell that has one and changes nothing with F9 where nothing can move or nobody may edit [cap:SH-32] [cap:SH-40]', async () => {
  await opened([['Words', 2, '=B1*2']], async (page, id, boss, reads) => {
    await boss.edit(id, [{ edit: 'setStyle', range: 'Sheet1!A2:A3', numberFormat: '0.00' }])
    const revision = async () => (await boss.read(id))['revision']
    for (const [cell, text] of [
      ['A2', '=DATE(2026,1,31)'],
      ['A4', '46053'],
    ] as const) {
      await toCell(page, cell)
      await page.keyboard.type(text)
      await page.keyboard.press('Enter')
    }
    await page.getByRole('gridcell', { name: '46053.00', exact: true }).waitFor({ timeout: 12_000 })
    await page.getByRole('gridcell', { name: '46053', exact: true }).waitFor({ timeout: 12_000 })
    await saved(page)
    const still = await revision()
    await toCell(page, 'A1')
    await page.keyboard.press('F9')
    await page.getByText('Every result is up to date', { exact: true }).first().waitFor({ timeout: 12_000 })
    expect(await revision()).toBe(still)
    await boss.edit(id, [{ edit: 'setCells', at: 'Sheet1!D1', values: [['=RANDARRAY(1,2)']] }])
    const reader = await reads()
    await toCell(reader, 'A1')
    const drawn = await cellsOf(boss, id, 'Sheet1!D1:E1')
    await reader.keyboard.press('F9')
    await reader.getByText('You can look at this file, and not change it', { exact: true }).first().waitFor()
    expect(await reader.getByRole('dialog').count()).toBe(0)
    expect(await cellsOf(boss, id, 'Sheet1!D1:E1')).toEqual(drawn)
  })
}, 180_000)

it('S06 shows a date when a person types a date formula and draws new random numbers on request [cap:SH-32] [cap:SH-40]', async () => {
  await opened([['Words']], async (page, id, boss) => {
    const typed = async (cell: string, text: string) => {
      await toCell(page, cell)
      await page.keyboard.type(text)
      await page.keyboard.press('Enter')
    }
    const shows = async (cell: string, text: string) => {
      await toCell(page, cell)
      await until(() => page.getByRole('gridcell', { selected: true }).first().innerText(), text, 12)
    }
    await typed('A2', '=DATE(2026,1,31)')
    await typed('A3', '=DATE(2026,1,31)+7')
    await typed('A4', '=YEAR(DATE(2026,1,31))')
    await typed('A5', '=RANDARRAY(2,2)')
    await saved(page)
    await shows('A2', '1/31/2026')
    await shows('A3', '2/7/2026')
    await shows('A4', '2026')
    const drawn = await cellsOf(boss, id, 'Sheet1!A5:B6')
    await page.keyboard.press('F9')
    await until(
      async () => JSON.stringify(await cellsOf(boss, id, 'Sheet1!A5:B6')) === JSON.stringify(drawn),
      false,
      12,
    )
    const again = (await cellsOf(boss, id, 'Sheet1!A5:B6')).flat().map(Number)
    expect(again.filter((n) => n > 0 && n < 1)).toHaveLength(4)
  })
}, 180_000)
