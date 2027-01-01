import { OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { cellsIn, given, importCopy, sheetWith } from '../server/changed-in-office.ts'
import { builtPage } from './built-pages.ts'
import { saved, toCell, until } from './hands.ts'
import { guest } from './recovery-guest.ts'
import { Site } from './site.ts'

const part = 'xl/customData/plugin.bin',
  plugin = Uint8Array.of(1, 2, 3, 5, 8, 13)
const whileOffline = 'Failed to load resource: net::ERR_INTERNET_DISCONNECTED'
function withPlugin(bytes: Uint8Array): Uint8Array {
  const file = OfficePackage.open(bytes)
  file.setBytes(part, plugin, 'application/octet-stream')
  file.relate('xl/workbook.xml', 'urn:example:plugin', part)
  return file.save()
}
const appFolder = await builtPage('app', guest)

it('E05 F05 downloads an imported workbook with an edit recovered after a closed tab and everything beside it [cap:SH-67]', async () => {
  const site = await Site.open({ appFolder })
  try {
    const { boss, shared } = await site.found(),
      source = await sheetWith(boss, 'Costs', [[10, 20, '=A1+B1']], shared),
      id = await importCopy(boss, source, 'xlsx', withPlugin(await given(boss, source)), shared),
      { page, context, problems } = await site.as(boss, '/files/' + id)
    await page.getByRole('grid').waitFor()
    await saved(page)
    expect(problems).toEqual([])
    await context.setOffline(true)
    await toCell(page, 'A1')
    await page.keyboard.type('77')
    await page.keyboard.press('Enter')
    await page.getByText('Pending changes saved on this device', { exact: true }).waitFor()
    await page.close()
    expect(problems.filter((problem) => problem !== whileOffline)).toEqual([])
    const early = OfficePackage.open(await given(boss, id))
    expect(await cellsIn(boss, id, 'Sheet1!A1:C1')).toEqual([[10, 20, 30]])
    expect(early.bytes(part)).toEqual(plugin)
    await boss.edit(id, [{ edit: 'setCells', at: 'Sheet1!B1', values: [[88]] }])
    await context.setOffline(false)
    const again = await context.newPage()
    await again.goto(site.address + '/files/' + id)
    await again.getByRole('grid').waitFor()
    await until(() => cellsIn(boss, id, 'Sheet1!A1:C1'), [[77, 88, 165]])
    await saved(again)
    const bytes = await given(boss, id)
    expect(OfficePackage.open(bytes).bytes(part)).toEqual(plugin)
    const copy = await importCopy(boss, id, 'xlsx', bytes, shared)
    expect(await cellsIn(boss, copy, 'Sheet1!A1:C1')).toEqual([[77, 88, 165]])
    await context.close()
  } finally {
    await site.close()
  }
}, 120_000)
