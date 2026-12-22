import { expect, it } from 'vitest'
import { sheetWith } from '../server/changed-in-office.ts'
import { cellsOf, saved, toCell, until } from './hands.ts'
import { Site } from './site.ts'

it('S09 duplicates a tab, drags the copy before the original and recalculates only that copy on reopen [cap:SH-01]', async () => {
  const site = await Site.open({
    announced: {
      announced: {
        'edit spreadsheet copySheet': '2026-12-20',
        'edit spreadsheet moveSheet': '2026-12-20',
        'edit spreadsheet setCells': '2026-12-20',
      },
      able: {},
    },
  })
  try {
    const { boss, shared } = await site.found()
    const id = await sheetWith(boss, 'Budget', [[5, '=A1*3']], shared)
    const { page } = await site.as(boss, '/files/' + id)
    const first = page.getByRole('tab', { name: 'Sheet1', exact: true })
    const duplicate = page.getByRole('tab', { name: 'Sheet1 copy', exact: true })
    const order = () => page.getByRole('tab', { name: /^Sheet1( copy)?$/ }).allTextContents()
    await first.waitFor()
    await saved(page)
    await first.click({ button: 'right' })
    await page.getByRole('menuitem', { name: 'Duplicate', exact: true }).click()
    await duplicate.waitFor()
    await saved(page)
    expect(await order()).toEqual(['Sheet1', 'Sheet1 copy'])
    await duplicate.dragTo(first)
    await until(order, ['Sheet1 copy', 'Sheet1'])
    await duplicate.click()
    await toCell(page, 'A1')
    await page.keyboard.type('8')
    await page.keyboard.press('Enter')
    const copy = () => cellsOf(boss, id, "'Sheet1 copy'!A1:B1")
    await until(copy, [[8, 24]])
    await saved(page)
    expect(await cellsOf(boss, id, 'Sheet1!A1:B1')).toEqual([[5, 15]])
    await page.reload()
    await first.waitFor()
    await saved(page)
    expect(await order()).toEqual(['Sheet1 copy', 'Sheet1'])
    expect(await copy()).toEqual([[8, 24]])
    expect(await cellsOf(boss, id, 'Sheet1!A1:B1')).toEqual([[5, 15]])
  } finally {
    await site.close()
  }
}, 120000)
