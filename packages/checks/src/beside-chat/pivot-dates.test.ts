import { expect, it } from 'vitest'
import { overHttp } from '../server/over-http.ts'
import { overMcp } from '../server/over-mcp.ts'
import { agentOf, idIn } from '../server/test-office.ts'
import { cellsOf, until } from './hands.ts'
import { Site } from './site.ts'


it('S11 narrows a linked timeline with keyboard controls and restores all dates by MCP', async () => {
  const site = await Site.open({ announced: { announced: { 'edit spreadsheet setTable': '2026-12-20', 'edit spreadsheet setPivot': '2026-12-20', 'edit spreadsheet setCells': '2026-12-20' }, able: {} } })
  try {
    const { boss, shared } = await site.found(), auth = await agentOf(boss), http = overHttp(auth, site.address).caller, mcp = overMcp(auth, site.address)
    const id = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Dates', in: shared }))
    const values = [['Team', 'Date', 'Sales'], ['East', 45656, 8], ['East', 45657, 10], ['East', 45658.9, 14], ['East', 45659, 18]]
    const pivot = { edit: 'setPivot', at: 'Sheet1!F2', source: 'Sheet1!A1:C5', rows: 'Team', columns: 'Date', columnDates: 'quarter', values: 'Sales' }
    await http.edit(id, [{ edit: 'setCells', at: 'Sheet1!A1', values }, pivot, { ...pivot, at: 'Sheet1!L2', aggregate: 'count', filtersFrom: pivot.at }])
    const { page } = await site.as(boss, `/files/${id}`)
    await page.getByRole('grid').waitFor()
    await page.getByRole('status').filter({ hasText: /Saved/ }).waitFor()
    await page.getByRole('button', { name: 'Insert and delete', exact: true }).click({ timeout: 8000 })
    await page.getByRole('menuitem', { name: /^Table/ }).click({ timeout: 8000 })
    await page.getByText('Analyze Sheet1!F2', { exact: true }).click({ timeout: 8000 })
    await page.getByRole('combobox', { name: 'Date field' }).selectOption('Date')
    await page.getByRole('slider', { name: 'First included date' }).press('ArrowRight', { timeout: 5000 })
    await page.getByRole('slider', { name: 'Last included date' }).press('ArrowLeft', { timeout: 5000 })
    expect(await page.getByLabel('From date').inputValue()).toBe('2024-12-31')
    expect(await page.getByLabel('Through date').inputValue()).toBe('2025-01-01')
    await page.getByRole('button', { name: 'Apply analysis' }).click()
    await until(() => cellsOf(http, id, 'Sheet1!I5'), [[24]], 10)
    expect(await cellsOf(mcp, id, 'Sheet1!O5')).toEqual([[2]])
    await mcp.edit(id, [{ edit: 'setPivot', at: pivot.at, dateWindow: null }])
    expect(await cellsOf(http, id, 'Sheet1!O5')).toEqual([[4]])
  } finally { await site.close() }
}, 90_000)
