import { expect, it } from 'vitest'
import { overHttp } from '../server/over-http.ts'
import { overMcp } from '../server/over-mcp.ts'
import { agentOf } from '../server/test-office.ts'
import { chart, refresh, placed, marked, initial, largest } from '../server/pivot-chart-members.ts'
import { cellsOf, until } from './hands.ts'
import { Site } from './site.ts'

it('S11 H14 sorts a linked pivot in the editor and reads its marked chart after an agent sort [cap:SH-56] [cap:CMD-SPREADSHEET-SET-PIVOT]', async () => {
  const site = await Site.open({
    announced: {
      announced: {
        'edit spreadsheet setTable': '2026-12-20',
        'edit spreadsheet setCells': '2026-12-20',
        'edit spreadsheet setPivot': '2026-12-20',
        'edit spreadsheet addChart': '2026-12-20',
        'edit spreadsheet setSeries': '2026-12-20',
      },
      able: {},
    },
  })
  try {
    const { boss, shared } = await site.found(),
      auth = await agentOf(boss)
    const http = overHttp(auth, site.address).caller,
      mcp = overMcp(auth, site.address)
    const id = await placed(boss, shared)
    expect(await marked(boss, id)).toEqual(initial)
    const { page } = await site.as(boss, '/files/' + id)
    await page.getByRole('grid').waitFor()
    await page.getByRole('status').filter({ hasText: /Saved/ }).waitFor()
    await page.getByRole('button', { name: 'Insert and delete', exact: true }).click({ timeout: 8000 })
    await page.getByRole('menuitem', { name: /^Table/ }).click({ timeout: 8000 })
    const panel = page.getByRole('region', { name: 'Pivot tables' })
    await panel.getByText('Analyze ' + refresh.at, { exact: true }).click({ timeout: 8000 })
    expect(await panel.getByRole('combobox', { name: 'Linked chart' }).inputValue()).toBe(chart)
    await panel.getByText('Change fields or move').click()
    const form = panel.getByRole('group', { name: 'Edit ' + refresh.at })
    await form.getByRole('combobox', { name: 'Order rows by' }).selectOption('largest')
    await form.getByRole('button', { name: 'Update pivot' }).click()
    await until(() => cellsOf(http, id, 'Sheet1!F4'), [['West']], 10)
    expect(await marked(boss, id)).toEqual(largest)
    await mcp.edit(id, [{ ...refresh, rowOrder: 'label' }])
    await until(() => cellsOf(http, id, 'Sheet1!F4'), [['East']], 10)
    expect(await marked(boss, id)).toEqual(initial)
  } finally {
    await site.close()
  }
}, 90000)
