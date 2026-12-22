import { expect, it } from 'vitest'
import { sheetWith } from '../server/changed-in-office.ts'
import { overHttp } from '../server/over-http.ts'
import { overMcp } from '../server/over-mcp.ts'
import { agentOf, joins, idIn } from '../server/test-office.ts'
import { cellsOf, saved, until } from './hands.ts'
import { Site } from './site.ts'

it('N05 A07 discloses both currency functions and shares the regional input change through editor and agent undo [cap:FN-VALUE] [cap:FN-DOLLAR] [cap:CMD-SPREADSHEET-SET-CALCULATION]', async () => {
  const site = await Site.open({
    announced: {
      announced: { 'edit spreadsheet setCells': '2026-12-20', 'edit spreadsheet setCalculation': '2026-12-20' },
      able: {},
    },
  })
  try {
    const acme = await site.found(),
      boss = acme.boss,
      auth = await agentOf(boss),
      http = overHttp(auth, site.address).caller,
      mcp = overMcp(auth, site.address)
    const viewer = overMcp(await agentOf(await joins(site.office, acme, 'reader', 'viewer')), site.address)
    const id = await sheetWith(
      boss,
      'Regional sales',
      [['=IFERROR(DOLLAR("£7.20"),"no pounds")', '=IFERROR(VALUE("$3.50"),"no dollars")']],
      acme.shared,
    )
    const address = 'Sheet1!A1:B1',
      us = [['no pounds', 3.5]],
      gb = [['£7.20', 'no dollars']]
    expect(await cellsOf(http, id, address)).toEqual(us)
    const { page, problems } = await site.as(boss, '/files/' + id, { width: 1420, height: 900 })
    await page.getByRole('grid').waitFor()
    await saved(page)
    await page.getByRole('button', { name: 'Formulas', exact: true }).click({ timeout: 8000 })
    await page.getByRole('menuitem', { name: /^How this file calculates/ }).click({ timeout: 8000 })
    const dialog = page.getByRole('dialog', { name: 'How this file calculates' })
    await dialog.waitFor({ timeout: 8000 })
    const region = dialog.getByRole('combobox', { name: 'Currency for DOLLAR and VALUE', exact: true })
    expect(await region.count()).toBe(1)
    await region.selectOption('GB')
    await dialog.getByRole('button', { name: 'Save', exact: true }).click()
    await until(() => cellsOf(mcp, id, address), gb, 10)
    await saved(page)
    expect(await cellsOf(http, id, address)).toEqual(gb)
    const setting = { edit: 'setCalculation', currencyRegion: 'US' }
    expect(await viewer.tryEdit(id, [setting])).toHaveProperty('refused', 'not_allowed')
    expect(await cellsOf(viewer, id, address)).toEqual(gb)
    const change = await http.edit(id, [setting])
    expect(await cellsOf(mcp, id, address)).toEqual(us)
    await mcp.do('undo', { of: [idIn(change, 'change')] })
    expect(await cellsOf(http, id, address)).toEqual(gb)
    expect(problems).toEqual([])
  } finally {
    await site.close()
  }
}, 120000)
