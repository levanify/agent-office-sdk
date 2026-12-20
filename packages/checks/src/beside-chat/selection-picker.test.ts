import { expect, it } from 'vitest'
import { overHttp } from '../server/over-http.ts'
import { overMcp } from '../server/over-mcp.ts'
import { agentOf, idIn } from '../server/test-office.ts'
import { cellsOf, saved, until } from './hands.ts'
import { Site } from './site.ts'

it('N12 finds both selection functions and inserts the repeated choice [cap:FN-COMBIN] [cap:FN-COMBINA]', async () => {
  const site = await Site.open({ announced: { announced: { 'edit spreadsheet setCells': '2026-12-20' }, able: {} } })
  try {
    const { boss, shared } = await site.found(), auth = await agentOf(boss)
    const http = overHttp(auth, site.address).caller, mcp = overMcp(auth, site.address)
    const id = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Picker', in: shared }))
    const source = [[4]]
    await http.edit(id, [{ edit: 'setCells', at: 'Sheet1!B1', values: source }])
    const { page } = await site.as(boss, `/files/${id}`)
    await page.getByRole('grid').waitFor()
    await saved(page)
    await page.getByRole('button', { name: 'Functions', exact: true }).click()
    const search = page.getByRole('searchbox', { name: 'Search functions' })
    await search.fill('combi')
    for (const name of ['COMBIN', 'COMBINA']) expect(await page.getByRole('option', { name, exact: true }).count()).toBe(1)
    await page.getByRole('option', { name: 'COMBINA', exact: true }).click()
    await page.getByRole('button', { name: 'Use it', exact: true }).click()
    await page.keyboard.insertText('B1,2')
    await page.keyboard.press('Enter')
    await until(() => cellsOf(http, id, 'Sheet1!A1'), [[10]], 10)
    await mcp.edit(id, [{ edit: 'setCells', at: 'Sheet1!B1', values: [[5]] }])
    await until(() => cellsOf(http, id, 'Sheet1!A1'), [[15]], 10)
  } finally { await site.close() }
}, 90_000)
