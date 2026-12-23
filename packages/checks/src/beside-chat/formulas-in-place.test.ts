import type { Page } from 'playwright-core'
import { expect, it } from 'vitest'
import { sheetWith } from '../server/changed-in-office.ts'
import { saved } from './hands.ts'
import { Site } from './site.ts'

const shows = async (page: Page, texts: readonly string[]) => {
  for (const text of texts)
    await page.getByRole('gridcell', { name: text, exact: true }).waitFor({ state: 'attached', timeout: 8_000 })
}
const toggle = async (page: Page) => {
  await page.getByRole('button', { name: 'View', exact: true }).click()
  await page
    .getByRole('menuitem', { name: /^Formulas in place of results/ })
    .or(page.getByRole('menuitemcheckbox', { name: /^Formulas in place of results/ }))
    .click()
  await saved(page)
}

it('S17 shows the formulas from the View menu, undoes it, and shows them again after reopening [cap:CMD-SPREADSHEET-SET-SHEET-VIEW]', async () => {
  const site = await Site.open()
  try {
    const { boss, shared } = await site.found()
    const id = await sheetWith(
      boss,
      'Totals',
      [
        [5, 7],
        ['=SUM(A1:B1)', '=A2*2'],
      ],
      shared,
    )
    const { page } = await site.as(boss, '/files/' + id)
    await page.getByRole('grid').waitFor()
    await saved(page)
    await shows(page, ['12', '24'])
    await toggle(page)
    await shows(page, ['5', '7', '=SUM(A1:B1)', '=A2*2'])
    await page.reload()
    await page.getByRole('grid').waitFor()
    await shows(page, ['=SUM(A1:B1)', '=A2*2'])
    await toggle(page)
    await shows(page, ['12', '24'])
    await page.getByRole('button', { name: /^Undo \(/ }).click()
    await saved(page)
    await shows(page, ['=SUM(A1:B1)', '=A2*2'])
    expect(await page.getByRole('gridcell', { name: '12', exact: true }).count()).toBe(0)
  } finally {
    await site.close()
  }
}, 120_000)
