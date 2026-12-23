import { expect, it } from 'vitest'
import { overHttp } from '../server/over-http.ts'
import { agentOf, idIn } from '../server/test-office.ts'
import { cellsOf, saved, toCell, until } from './hands.ts'
import { Site } from './site.ts'

it('S12 S13 S08 sorts and filters by the displayed style while retaining a manually hidden row [cap:SH-19] [cap:SH-20] [cap:SH-21] [cap:SH-23] [cap:CMD-SPREADSHEET-SET-FILTER] [cap:CMD-SPREADSHEET-SET-HIDDEN] [cap:CMD-SPREADSHEET-SORT]', async () => {
  const announced = Object.fromEntries(
    ['setConditionalFormats', 'setCells', 'sort', 'setFilter', 'setHidden'].map((name) => [
      'edit spreadsheet ' + name,
      '2026-12-20',
    ]),
  )
  const site = await Site.open({ announced: { announced, able: {} } })
  try {
    const { boss, shared } = await site.found(),
      auth = await agentOf(boss),
      http = overHttp(auth, site.address).caller
    const id = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Priority', in: shared }))
    await http.edit(id, [
      {
        edit: 'setCells',
        at: 'Sheet1!A1',
        values: [
          ['Product', 'Price', 'Region'],
          ['pen', 2, 'West'],
          ['ink', 9, 'East'],
          ['bag', 4, 'East'],
          ['clip', 9, 'East'],
          ['paper', 5, 'West'],
        ],
      },
      { edit: 'setCells', at: 'Sheet1!E1', values: [['=SUBTOTAL(9,B2:B6)', '=SUBTOTAL(109,B2:B6)']] },
      {
        edit: 'setConditionalFormats',
        range: 'Sheet1!A2:A6',
        rules: [{ when: 'formula', formula: '=$B2>=9', look: { fill: '#FFC000', colour: '#FFC000' } }],
      },
      { edit: 'setFilter', range: 'Sheet1!A1:C6', columns: [] },
    ])
    const { page } = await site.as(boss, '/files/' + id)
    await page.setViewportSize({ width: 1450, height: 1000 })
    const names = () => cellsOf(http, id, 'Sheet1!A2:A6')
    const totals = () => cellsOf(http, id, 'Sheet1!E1:F1')
    await page.getByRole('grid').waitFor()
    await saved(page)
    await toCell(page, 'A1:C6')
    await page.getByRole('button', { name: 'Data', exact: true }).click({ timeout: 8000 })
    await page.getByRole('menuitem', { name: /Sort by several columns/ }).click({ timeout: 8000 })
    const dialog = page.getByRole('dialog', { name: 'Sort A1:C6' })
    const headings = dialog.getByRole('checkbox', { name: 'The first row holds headings' })
    if (!(await headings.isChecked({ timeout: 7000 }))) await headings.press('Space')
    await dialog
      .getByRole('combobox', { name: 'Sort on', exact: true })
      .selectOption({ label: 'Displayed fill colour' })
    await dialog.getByRole('button', { name: 'Add a column' }).click()
    await dialog.getByRole('combobox', { name: 'Then by', exact: true }).selectOption({ label: 'Region' })
    await dialog.getByRole('button', { name: 'Sort', exact: true }).click()
    const ordered = [['ink'], ['clip'], ['bag'], ['pen'], ['paper']]
    await until(names, ordered, 9)
    await toCell(page, 'A3')
    await page.keyboard.press('ControlOrMeta+9')
    await until(totals, [[29, 20]], 9)
    const menu = page.getByRole('dialog', { name: 'Filter' })
    const open = async () => {
      await toCell(page, 'A1')
      const sheet = await page.locator('.ao-grid-scroll').boundingBox()
      if (sheet === null) throw new Error('No sheet on the page')
      await page.mouse.click(sheet.x + 88, sheet.y + 32, { delay: 300 })
      await menu.waitFor({ timeout: 8000 })
    }
    await open()
    await menu.getByRole('combobox', { name: 'Show', exact: true }).selectOption({ label: 'Displayed font colour' })
    await menu.getByRole('button', { name: 'Apply colour' }).click()
    await until(totals, [[18, 9]], 9)
    await page.getByRole('button', { name: /^Undo \(/ }).click()
    await until(totals, [[29, 20]], 9)
    await page.getByRole('button', { name: /^Redo \(/ }).click()
    await until(totals, [[18, 9]], 9)
    await page.reload()
    await saved(page)
    await open()
    expect(await menu.getByRole('combobox', { name: 'Show', exact: true }).inputValue()).toBe('font')
    await menu.getByRole('button', { name: 'Show every value' }).click()
    await until(totals, [[29, 20]], 9)
    expect(await names()).toEqual(ordered)
  } finally {
    await site.close()
  }
}, 120000)
