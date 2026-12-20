import { expect, it } from 'vitest'
import { overHttp } from '../server/over-http.ts'
import { overMcp } from '../server/over-mcp.ts'
import { agentOf, idIn } from '../server/test-office.ts'
import { cellsOf, until } from './hands.ts'
import { Site } from './site.ts'

it('S10 N05 protects an existing workbook function from duplicate creation in the editor, HTTP and MCP', async () => {
  const site = await Site.open({ announced: { announced: { 'edit spreadsheet setName': '2026-12-20', 'edit spreadsheet setCells': '2026-12-20' }, able: {} } })
  try {
    const { boss, shared } = await site.found(), auth = await agentOf(boss), http = overHttp(auth, site.address).caller, mcp = overMcp(auth, site.address)
    const id = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Functions', in: shared }))
    const create = { edit: 'setName', name: 'TimesTwo', means: '=LAMBDA(n,n*2)', onConflict: 'refuse' }
    await http.edit(id, [create])
    await mcp.edit(id, [{ edit: 'setCells', at: 'Sheet1!A1', values: [['=TimesTwo(10)']] }])
    const duplicate = { ...create, name: 'timestwo', means: '=LAMBDA(n,n*3)' }
    for (const client of [http, mcp]) expect(await client.tryEdit(id, [duplicate])).toHaveProperty('refused', 'name_taken')
    const { page } = await site.as(boss, `/files/${id}`)
    await page.getByRole('grid').waitFor()
    await page.getByRole('status').filter({ hasText: /Saved/ }).waitFor()
    await page.getByRole('button', { name: 'Formulas', exact: true }).click({ timeout: 8000 })
    await page.getByRole('menuitem', { name: /^Names/ }).click({ timeout: 8000 })
    await page.getByRole('button', { name: 'Name the chosen cells' }).click()
    await page.getByRole('textbox', { name: 'Name', exact: true }).fill(duplicate.name)
    await page.getByRole('textbox', { name: 'Cells or formula' }).fill(duplicate.means)
    expect(await page.getByRole('button', { name: 'Add', exact: true }).isDisabled()).toBe(true)
    expect(await cellsOf(http, id, 'Sheet1!A1')).toEqual([[20]])
    await page.getByRole('button', { name: 'Cancel', exact: true }).click()
    await page.getByRole('button', { name: 'Change TimesTwo' }).click()
    await page.getByRole('textbox', { name: 'Cells or formula' }).fill(duplicate.means)
    await page.getByRole('button', { name: 'Save', exact: true }).click()
    await until(() => cellsOf(mcp, id, 'Sheet1!A1'), [[30]], 10)
  } finally { await site.close() }
}, 90_000)
