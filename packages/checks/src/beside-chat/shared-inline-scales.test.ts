import { OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { given } from '../server/changed-in-office.ts'
import { overHttp } from '../server/over-http.ts'
import { overMcp } from '../server/over-mcp.ts'
import { agentOf, idIn, joins } from '../server/test-office.ts'
import { toCell, until } from './hands.ts'
import { Site } from './site.ts'
it('S28 keeps an agent-created shared sparkline group when the author edits one source in the grid [cap:SH-59]', async () => {
  const site = await Site.open({
    announced: {
      announced: { 'edit spreadsheet setSparkline': '2026-12-20', 'edit spreadsheet setCells': '2026-12-20' },
      able: {},
    },
  })
  try {
    const org = await site.found(),
      { boss, shared } = org
    const auth = await agentOf(boss),
      http = overHttp(auth, site.address).caller,
      mcp = overMcp(auth, site.address)
    const viewer = overMcp(await agentOf(await joins(site.office, org, 'reader', 'viewer')), site.address)
    const id = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Sales', in: shared }))
    await http.edit(id, [
      {
        edit: 'setCells',
        at: 'Sheet1!A1',
        values: [
          [3, null, 8, 5],
          [20, 9, 3, 10],
          [40, 70, 11, 80],
        ],
      },
    ])
    const edit = {
      edit: 'setSparkline',
      target: 'Sheet1!E1:E2',
      source: 'Sheet1!A1:D2',
      kind: 'line',
      shared: true,
      markers: true,
      colour: '#CC4477',
    }
    expect(await viewer.tryEdit(id, [edit])).toHaveProperty('refused', 'not_allowed')
    await mcp.edit(id, [edit])
    const read = async () => {
      const xml = OfficePackage.open(await given(boss, id)).text('xl/worksheets/sheet1.xml') ?? ''
      return { groups: xml.match(/<x14:sparklineGroup\b/g)?.length, source: xml.includes('Sheet1!A3:D3') }
    }
    expect(await read()).toEqual({ groups: 1, source: false })
    const { page } = await site.as(boss, '/files/' + id)
    await page.getByRole('grid').waitFor()
    await page.getByRole('status').filter({ hasText: /Saved/ }).waitFor()
    await toCell(page, 'E2')
    await page.getByRole('button', { name: 'Insert and delete', exact: true }).click({ timeout: 8000 })
    await page.getByRole('menuitem', { name: 'Sparklines' }).click({ timeout: 8000 })
    expect(await page.getByRole('checkbox', { name: 'Use the same scale' }).isChecked()).toBe(true)
    await page.getByRole('textbox', { name: 'Source data' }).fill('A3:D3')
    await page.getByRole('button', { name: 'Apply sparklines' }).click()
    const query = { id, what: 'object', place: 'Sheet1!E2' }
    await until(async () => JSON.stringify(await http.do('fetch', query)).includes('Sheet1!A3:D3'), true, 10)
    expect(await read()).toEqual({ groups: 1, source: true })
    expect(await mcp.do('fetch', query)).toMatchObject({
      objects: [{ cell: { sparkline: { shared: true, source: 'Sheet1!A3:D3', markers: true } } }],
    })
  } finally {
    await site.close()
  }
}, 90000)
