import { OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { overHttp } from '../server/over-http.ts'
import { overMcp } from '../server/over-mcp.ts'
import { agentOf, idIn } from '../server/test-office.ts'
import { WorkingAgent } from '../server/working-agent.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('H14 S22 edits a chart in the grid, exports its fit and paired errors and changes both over the wire', async () => {
  const site = await Site.open({ announced: { announced: { 'edit spreadsheet setSeries': '2026-12-20', 'edit spreadsheet setCells': '2026-12-20', 'edit spreadsheet addChart': '2026-12-20' }, able: {} } })
  try {
    const { boss, shared } = await site.found(), auth = await agentOf(boss), http = overHttp(auth, site.address).caller, mcp = overMcp(auth, site.address)
    const id = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Sales chart', in: shared })), agent = new WorkingAgent(auth)
    const xml = async (): Promise<string> => {
      const file = OfficePackage.open(await agent.bytesOf(await agent.does('download', { id, format: 'office' })))
      return file.text(file.paths.find((p) => /^xl\/charts\/chart\d+\.xml$/.test(p)) ?? '') ?? ''
    }
    const values = [['Month', 'Sales'], ['May', 12], ['June', 18], ['July', 30]]
    await http.edit(id, [{ edit: 'setCells', at: 'Sheet1!A1', values }, { edit: 'addChart', on: 'Sheet1!E2', kind: 'line', title: 'Sales', data: { range: 'Sheet1!A1:B4' } }])
    const { page } = await site.as(boss, `/files/${id}`)
    const grid = await page.getByRole('grid').boundingBox()
    if (grid === null) throw new Error('No grid')
    await page.mouse.dblclick(grid.x + 34 + 4 * 64 + 40, grid.y + 120)
    const panel = page.getByRole('region', { name: 'Series', exact: true })
    await panel.getByRole('checkbox', { name: 'Linear trendline' }).check({ timeout: 8000 })
    await panel.getByRole('combobox', { name: 'Error bars' }).selectOption('paired')
    await panel.getByLabel('Plus', { exact: true }).fill('1, 2, 4')
    const apply = panel.getByRole('button', { name: 'Apply error bars' })
    expect(await apply.isDisabled()).toBe(true)
    await panel.getByLabel('Minus', { exact: true }).fill('1, 0, 3')
    await apply.click()
    await until(xml, expect.stringContaining('<c:errValType val="cust"'), 10)
    const saved = await xml()
    expect(saved).toContain('<c:trendlineType val="linear"')
    expect(saved).toMatch(/<c:plus>.*<c:v>4<\/c:v>.*<c:minus>.*<c:v>3<\/c:v>/s)
    const series = { edit: 'setSeries', series: 1, chart: 'Sheet1!Chart 1' }
    await mcp.edit(id, [{ ...series, errors: { percent: 7 } }])
    expect(await xml()).toContain('<c:errValType val="percentage"')
    await http.edit(id, [{ ...series, errors: null, fit: null }])
    expect(await xml()).not.toMatch(/<c:(?:trendline|errBars)/)
  } finally { await site.close() }
}, 90_000)
