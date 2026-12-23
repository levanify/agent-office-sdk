import type { Page } from 'playwright-core'
import { expect, it } from 'vitest'
import { sheetWith } from '../server/changed-in-office.ts'
import { saved, toCell } from './hands.ts'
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

it('S17 never shows, reads out, finds or opens a hidden formula on a protected sheet that shows formulas [cap:CMD-SPREADSHEET-SET-SHEET-VIEW]', async () => {
  const site = await Site.open()
  try {
    const { boss, shared } = await site.found()
    const id = await sheetWith(boss, 'Hidden', [['=2*3', '=2*4']], shared)
    await boss.edit(id, [
      { edit: 'setStyle', range: 'Sheet1!A1', hidden: true },
      { edit: 'setStyle', range: 'Sheet1!C1:C3', locked: false },
      { edit: 'setSheetView', sheet: 'Sheet1', formulas: true },
      { edit: 'protectSheet', sheet: 'Sheet1', on: true },
    ])
    const { page } = await site.as(boss, '/files/' + id)
    const button = (name: string) => page.getByRole('button', { name, exact: true })
    const seen: string[] = []
    const look = async (where: string) => {
      await page.waitForTimeout(400)
      const found = await page.evaluate(() => {
        const written = [...document.querySelectorAll('input, textarea')].flatMap((field) =>
          field instanceof HTMLInputElement || field instanceof HTMLTextAreaElement ? [field.value] : [],
        )
        return document.body.textContent.includes('=2*3') || written.includes('=2*3')
      })
      if (found) seen.push(where)
    }
    await page.getByRole('grid').waitFor()
    await toCell(page, 'B1')
    await shows(page, ['6', '=2*4'])
    await page.getByText(/^B1 8, formula =2\*4/).waitFor({ state: 'attached', timeout: 8_000 })
    await look('grid')
    await toCell(page, 'A1')
    await page.getByText(/^A1 6/).waitFor({ state: 'attached', timeout: 8_000 })
    await look('read out')
    await page.keyboard.press('F2')
    await look('typing in the cell')
    await page.keyboard.press('Escape')
    await toCell(page, 'A2')
    await page.keyboard.press("Control+'")
    await look('formula from above')
    await page.keyboard.press('Escape')
    await toCell(page, 'A1')
    await button('Formulas').click()
    await page.getByRole('menuitem', { name: /^Trace this cell/ }).click()
    await page.getByText('Trace a cell', { exact: true }).first().waitFor()
    await look('trace')
    await toCell(page, 'B2')
    await page.keyboard.press('ControlOrMeta+f')
    await page.getByRole('textbox', { name: 'Find', exact: true }).fill('2*3')
    await button('Find').click()
    await page.getByText(/^(Not found|1 of 1)$/).waitFor()
    if ((await page.getByText('1 of 1', { exact: true }).count()) > 0) seen.push('find')
    await toCell(page, 'A1')
    await page.keyboard.press('ControlOrMeta+c')
    await toCell(page, 'C2')
    await page.keyboard.press('ControlOrMeta+v')
    await saved(page)
    await look('paste')
    await page.getByText(/^C2 6/).waitFor({ state: 'attached', timeout: 8_000 })
    expect(seen).toEqual([])
  } finally {
    await site.close()
  }
}, 120_000)
