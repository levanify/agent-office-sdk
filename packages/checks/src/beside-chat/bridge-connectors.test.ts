import { OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { given } from '../server/changed-in-office.ts'
import { overHttp } from '../server/over-http.ts'
import { agentOf, idIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('H07 edits bridge connectors in Sheets and retains native line styles after source changes [cap:TC04]', async () => {
  const announced = Object.fromEntries(['setCells', 'addChart', 'setFinanceParts'].map((name) => ['edit spreadsheet ' + name, '2026-12-20']))
  const site = await Site.open({ announced: { announced, able: {} } })
  try {
    const { boss, shared } = await site.found(), http = overHttp(await agentOf(boss), site.address).caller
    const id = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Bridge', in: shared }))
    const xml = async () => {
      const file = OfficePackage.open(await given(boss, id))
      return file.text(file.paths.find((p) => /^xl\/charts\/chart\d+\.xml$/.test(p)) ?? '') ?? ''
    }
    const values = [['Period', 'A'], ['Open', 100], ['Change', -130], ['Close', -30]]
    await http.edit(id, [{ edit: 'setCells', at: 'Sheet1!A1', values }, { edit: 'addChart', on: 'Sheet1!E2', kind: 'bridge', data: { labels: 'Sheet1!A2:A4', series: [{ name: 'Step', values: 'Sheet1!B2:B4' }] } }])
    const { page } = await site.as(boss, `/files/${id}`)
    const grid = await page.getByRole('grid').boundingBox()
    if (grid === null) throw new Error('No grid')
    await page.mouse.dblclick(grid.x + 34 + 4 * 64 + 40, grid.y + 120)
    const panel = page.getByRole('region', { name: 'Bridge connectors', exact: true }), width = panel.getByLabel('Connector width')
    expect(await width.inputValue({ timeout: 8000 })).toBe('0.75')
    await width.fill('2')
    await width.press('Enter')
    await until(async () => (await xml()).match(/<a:ln w="25400"/g)?.length, 3, 10)
    await panel.getByLabel('Connector line').selectOption('dotted')
    await until(async () => (await xml()).match(/<a:prstDash val="sysDot"/g)?.length, 3, 10)
    await http.edit(id, [{ edit: 'setCells', at: 'Sheet1!B2', values: [[null], [-140], [-30]] }])
    const after = await xml()
    expect(after).toContain('<c:v>110</c:v>')
    expect(after).toContain('Chart data')
    expect(after.match(/<a:ln w="25400"/g)).toHaveLength(3)
    expect(after.match(/<a:prstDash val="sysDot"/g)).toHaveLength(3)
  } finally { await site.close() }
}, 90_000)
