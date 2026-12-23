import { expect, it } from 'vitest'
import { given, sheetWith, importCopy } from '../server/changed-in-office.ts'
import { overHttp } from '../server/over-http.ts'
import { overMcp } from '../server/over-mcp.ts'
import { agentOf, joins, idIn, numberIn } from '../server/test-office.ts'
import { cellsOf, saved, until } from './hands.ts'
import { Site } from './site.ts'

it('N05 A07 changes the workbook DOLLAR region with editor and agent permissions and keeps it in a copy [cap:FN-DOLLAR] [cap:CMD-SPREADSHEET-SET-CALCULATION]', async () => {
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
    const id = await sheetWith(boss, 'Cash', [['=DOLLAR(-1423.5)']], acme.shared)
    const address = 'Sheet1!A1',
      dollars = [['($1,423.50)']],
      pounds = [['-£1,423.50']]
    expect(await cellsOf(http, id, address)).toEqual(dollars)
    const setting = { edit: 'setCalculation', currencyRegion: 'GB' }
    const response = await mcp.tryEdit(id, [setting])
    expect(response).not.toHaveProperty('refused')
    expect(await cellsOf(viewer, id, address)).toEqual(pounds)
    const revision = numberIn(await boss.read(id))
    expect(await viewer.tryEdit(id, [{ ...setting, currencyRegion: 'US' }])).toHaveProperty('refused', 'not_allowed')
    expect(await http.tryEdit(id, [{ ...setting, currencyRegion: 'unknown' }])).toHaveProperty('refused', 'invalid')
    expect(numberIn(await boss.read(id))).toBe(revision)
    const copy = await importCopy(boss, id, 'xlsx', await given(http, id), acme.shared)
    await http.edit(copy, [{ edit: 'setCells', at: address, values: [['=DOLLAR(-7)']] }])
    expect(await cellsOf(mcp, copy, address)).toEqual([['-£7.00']])
    const { page, problems } = await site.as(boss, '/files/' + id, { width: 1420, height: 900 })
    await page.getByRole('grid').waitFor()
    await saved(page)
    await page.getByRole('button', { name: 'Formulas', exact: true }).click({ timeout: 8000 })
    await page.getByRole('menuitem', { name: /^How this file calculates/ }).click({ timeout: 8000 })
    const dialog = page.getByRole('dialog', { name: 'How this file calculates' })
    const region = dialog.getByRole('combobox', { name: 'Currency for DOLLAR' })
    expect(await region.inputValue({ timeout: 8000 })).toBe('GB')
    await region.selectOption('US')
    await dialog.getByRole('button', { name: 'Save', exact: true }).click()
    await until(() => cellsOf(mcp, id, address), dollars, 10)
    await saved(page)
    const change = await http.edit(id, [setting])
    expect(await cellsOf(viewer, id, address)).toEqual(pounds)
    await mcp.do('undo', { of: [idIn(change, 'change')] })
    expect(await cellsOf(http, id, address)).toEqual(dollars)
    expect(problems).toEqual([])
  } finally {
    await site.close()
  }
}, 120000)
