import { expect, it } from 'vitest'
import { overHttp } from '../server/over-http.ts'
import { overMcp } from '../server/over-mcp.ts'
import { agentOf, idIn } from '../server/test-office.ts'
import { cellsOf, until } from './hands.ts'
import { Site } from './site.ts'

it('S11 places pivot fields by keyboard and drag, moves the output and shares it with HTTP and MCP', async () => {
  const site = await Site.open({ announced: { announced: { 'edit spreadsheet setTable': '2026-12-20', 'edit spreadsheet setPivot': '2026-12-20', 'edit spreadsheet setCells': '2026-12-20' }, able: {} } })
  try {
    const { boss, shared } = await site.found(), auth = await agentOf(boss), http = overHttp(auth, site.address).caller, mcp = overMcp(auth, site.address)
    const id = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Pivot fields', in: shared }))
    const values = [['Team', 'Area', 'Total'], ['Z', 'East', 10], ['A', 'West', 20]]
    await http.edit(id, [{ edit: 'setCells', at: 'Sheet1!A1', values }, { edit: 'setTable', range: 'Sheet1!A1:C3', name: 'Data' }])
    const { page } = await site.as(boss, `/files/${id}`)
    await page.getByRole('grid').waitFor()
    await page.getByRole('status').filter({ hasText: /Saved/ }).waitFor()
    await page.getByRole('button', { name: 'Insert and delete', exact: true }).click({ timeout: 8000 })
    await page.getByRole('menuitem', { name: /^Table/ }).click({ timeout: 8000 })
    const panel = page.getByRole('region', { name: 'Pivot tables' })
    await panel.getByRole('button', { name: 'Swap rows and columns' }).press('Enter', { timeout: 8000 })
    await panel.getByRole('textbox', { name: 'Top left cell' }).fill('F2')
    await panel.getByRole('button', { name: 'Create pivot' }).click()
    await until(() => cellsOf(mcp, id, 'Sheet1!F3'), [['Area']], 10)
    await panel.getByText('Change fields or move').click()
    const form = panel.getByRole('group', { name: 'Edit Sheet1!F2' })
    const chip = form.locator('[draggable=true]').filter({ hasText: /^Team$/ })
    await chip.scrollIntoViewIfNeeded()
    const target = await form.getByRole('group', { name: 'Rows' }).boundingBox()
    if (target === null) throw new Error('The row field is not visible')
    await chip.hover()
    await page.mouse.down()
    await page.mouse.move(target.x + 14, target.y + 9, { steps: 15 })
    await page.mouse.up()
    expect(await form.getByRole('combobox', { name: 'Row field' }).locator('option:checked').innerText()).toBe('Team')
    expect(await form.getByRole('combobox', { name: 'Column field' }).locator('option:checked').innerText()).toBe('Area')
    await form.getByRole('textbox', { name: 'Top left cell' }).fill('G4')
    await form.getByRole('button', { name: 'Update pivot' }).click()
    await until(() => cellsOf(http, id, 'Sheet1!G5'), [['Team']], 10)
    expect(await cellsOf(mcp, id, 'Sheet1!F3')).toEqual([[null]])
    await mcp.edit(id, [{ edit: 'setPivot', at: 'Sheet1!G4', moveTo: 'Sheet1!L5' }])
    expect(await cellsOf(http, id, 'Sheet1!O9')).toEqual([[30]])
    await http.edit(id, [{ edit: 'setPivot', at: 'Sheet1!L5', moveTo: 'Sheet1!H6' }])
    expect(await cellsOf(mcp, id, 'Sheet1!K10')).toEqual([[30]])
    await panel.getByRole('combobox', { name: 'Pivot source' }).selectOption('range')
    await panel.getByRole('textbox', { name: 'Source range' }).fill('A1:C3')
    const create = panel.getByRole('group', { name: 'New pivot' })
    await create.getByRole('textbox', { name: 'Top left cell' }).fill('P3')
    await create.getByRole('button', { name: 'Create pivot' }).click()
    await until(() => cellsOf(http, id, 'Sheet1!S7'), [[30]], 10)
    await mcp.edit(id, [{ edit: 'setPivot', at: 'Sheet1!P3', aggregate: 'average' }])
    expect(await cellsOf(http, id, 'Sheet1!S7')).toEqual([[15]])
  } finally { await site.close() }
}, 90_000)
