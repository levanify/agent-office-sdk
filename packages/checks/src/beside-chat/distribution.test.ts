import { OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { overHttp } from '../server/over-http.ts'
import { overMcp } from '../server/over-mcp.ts'
import { agentOf, idIn } from '../server/test-office.ts'
import { WorkingAgent } from '../server/working-agent.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('H14 S22 exports the editor histogram and a Pareto snapshot created through MCP on a sheet', async () => {
  const site = await Site.open({ announced: { announced: { 'edit spreadsheet setCells': '2026-12-20', 'edit spreadsheet addChart': '2026-12-20' }, able: {} } })
  try {
    const { boss, shared } = await site.found(), auth = await agentOf(boss), http = overHttp(auth, site.address).caller, mcp = overMcp(auth, site.address)
    const id = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Distribution', in: shared })), agent = new WorkingAgent(auth)
    const charts = async (): Promise<string[]> => {
      const file = OfficePackage.open(await agent.bytesOf(await agent.does('download', { id, format: 'office' })))
      return file.paths.filter((p) => /^xl\/charts\/chart\d+\.xml$/.test(p)).map((p) => file.text(p) ?? '')
    }
    await http.edit(id, [{ edit: 'setCells', at: 'Sheet1!A1', values: [[0], [0], [2], [4], [6], [6]] }])
    const { page } = await site.as(boss, `/files/${id}`)
    await page.getByRole('grid').waitFor()
    await page.getByRole('button', { name: 'Insert and delete', exact: true }).click({ timeout: 8000 })
    await page.getByRole('menuitem', { name: /^Chart/ }).click({ timeout: 8000 })
    const dialog = page.getByRole('dialog', { name: 'Add a chart' })
    await dialog.getByLabel('Kind').selectOption('histogram', { timeout: 8000 })
    await dialog.getByLabel('Sample cells').fill('A1:A6')
    const bins = dialog.getByLabel('Upper bounds'), add = dialog.getByRole('button', { name: 'Add', exact: true })
    await bins.fill('4, 2')
    expect(await add.isDisabled()).toBe(true)
    await bins.fill('0, 3')
    await add.click()
    await until(async () => (await charts()).length, 1, 10)
    const [histogram] = await charts()
    expect(histogram).toMatch(/<c:barChart>.*Frequency.*<c:v>2<\/c:v>.*<c:v>1<\/c:v>.*<c:v>3<\/c:v>/s)
    await mcp.edit(id, [{ edit: 'addChart', kind: 'combo', on: 'Sheet1!N2', snapshotBins: [0, 3], data: { series: [{ values: 'Sheet1!A1:A6' }] } }])
    const saved = await charts()
    expect(saved).toHaveLength(2)
    expect(saved.join('')).toContain('Cumulative share')
    await http.edit(id, [{ edit: 'setCells', at: 'Sheet1!A1', values: [[9]] }])
    expect(await charts()).toEqual(saved)
  } finally { await site.close() }
}, 90_000)
