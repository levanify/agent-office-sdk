import { expect, it } from 'vitest'
import { sent } from '../server/changed-in-office.ts'
import { overHttp } from '../server/over-http.ts'
import { overMcp } from '../server/over-mcp.ts'
import { agentOf, idIn } from '../server/test-office.ts'
import { withWhatOnlyExcelKnows } from '../server/uploaded-for-examples.ts'
import { WorkingAgent } from '../server/working-agent.ts'
import { cellsOf, until } from './hands.ts'
import { Site } from './site.ts'

it('S22 L04 redirects an imported Excel link through MCP and refreshes the new source through HTTP', async () => {
  const site = await Site.open({ announced: { announced: { 'edit spreadsheet setOutsideLinks': '2026-12-20', 'edit spreadsheet setCells': '2026-12-20', 'edit spreadsheet updateLinks': '2026-12-20' }, able: {} } })
  try {
    const { boss, shared } = await site.found(), auth = await agentOf(boss), http = overHttp(auth, site.address).caller, mcp = overMcp(auth, site.address)
    const agent = new WorkingAgent(auth), source = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Revised budget', in: shared }))
    await http.edit(source, [{ edit: 'setCells', at: 'Sheet1!C6', values: [[57]] }])
    const seed = await agent.makes('spreadsheet', 'Plan', [{ edit: 'setCells', at: 'Sheet1!B3', values: [[6], ['=B3*2', '=B4+1']] }])
    const book = withWhatOnlyExcelKnows(await agent.bytesOf(await agent.does('download', { id: seed, format: 'office' })), 'direct')
    const from = await sent(boss, 'Plan.xlsx', book)
    const id = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Forecast', in: shared, asNew: true, from }))
    const ui = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Revision', in: shared, asNew: true, from: await sent(boss, 'Revision.xlsx', book) }))
    const { page } = await site.as(boss, `/files/${ui}`)
    await page.getByRole('grid').waitFor()
    await page.getByRole('button', { name: 'Data', exact: true }).click({ timeout: 8000 })
    await page.getByRole('menuitem', { name: /^Links and sources/ }).click({ timeout: 8000 })
    await page.getByRole('button', { name: 'Use a file here', exact: true }).click({ timeout: 8000 })
    const dialog = page.getByRole('dialog', { name: 'Use a file here instead' })
    await dialog.getByRole('textbox', { name: 'Find a spreadsheet' }).fill('Revised budget', { timeout: 8000 })
    await dialog.getByRole('button', { name: 'Find', exact: true }).click()
    await dialog.getByRole('combobox', { name: 'Spreadsheet', exact: true }).waitFor({ timeout: 8000 })
    await dialog.getByRole('button', { name: 'Add mapping' }).click({ timeout: 8000 })
    await dialog.getByLabel('Original range 1').fill('Plan!A1')
    const target = dialog.getByLabel('New range 1'), apply = dialog.getByRole('button', { name: 'Use it' })
    await target.fill('Sheet1!C6:D6')
    await dialog.getByRole('alert').filter({ hasText: /equal-sized/ }).waitFor({ timeout: 8000 })
    expect(await apply.isDisabled()).toBe(true)
    await target.fill('Sheet1!C6')
    await apply.click({ timeout: 8000 })
    await until(() => cellsOf(mcp, ui, 'Sheet1!B4:C4'), [[57, 58]], 10)
    await mcp.edit(id, [{ edit: 'setOutsideLinks', workbook: 'Budget.xlsx', become: { artifact: source, rangeMap: [{ from: 'Plan!A1', to: 'Sheet1!C6' }] } }])
    expect(await cellsOf(http, id, 'Sheet1!B4:C4')).toEqual([[57, 58]])
    await mcp.edit(source, [{ edit: 'setCells', at: 'Sheet1!C6', values: [[81]] }])
    await http.edit(id, [{ edit: 'updateLinks', links: 'all' }])
    expect(await cellsOf(mcp, id, 'Sheet1!B4:C4')).toEqual([[81, 82]])
  } finally { await site.close() }
}, 90_000)
