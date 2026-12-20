import { OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { given } from '../server/changed-in-office.ts'
import { overHttp } from '../server/over-http.ts'
import { agentOf, idIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('H06 sets and clears a fixed target from the number axis in Sheets [cap:TC02]', async () => {
  const announced = Object.fromEntries(['setCells', 'addChart', 'setAxis'].map((name) => ['edit spreadsheet ' + name, '2026-12-20']))
  const site = await Site.open({ announced: { announced, able: {} } })
  try {
    const { boss, shared } = await site.found(), http = overHttp(await agentOf(boss), site.address).caller
    const id = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Targets', in: shared }))
    const xml = async () => {
      const file = OfficePackage.open(await given(boss, id))
      return file.text(file.paths.find((p) => /^xl\/charts\/chart\d+\.xml$/.test(p)) ?? '') ?? ''
    }
    const values = [['Period', 'A', 'B'], ['First', 30, 50], ['Second', 60, 70]]
    await http.edit(id, [{ edit: 'setCells', at: 'Sheet1!A1', values }, { edit: 'addChart', on: 'Sheet1!E2', kind: 'stacked_column', data: { range: 'Sheet1!A1:C3', seriesIn: 'columns' } }])
    const { page } = await site.as(boss, `/files/${id}`)
    const grid = await page.getByRole('grid').boundingBox()
    if (grid === null) throw new Error('No grid')
    await page.mouse.dblclick(grid.x + 34 + 4 * 64 + 40, grid.y + 120)
    const panel = page.getByRole('region', { name: 'Number axis', exact: true }), base = panel.getByLabel('Base for 100%')
    expect(await panel.getByLabel('Number format').isEnabled({ timeout: 8000 })).toBe(true)
    expect(await base.count()).toBe(1)
    await base.fill('125')
    await base.press('Enter')
    await until(xml, expect.stringContaining('<c:custUnit val="125"'), 10)
    expect(await panel.getByLabel('Show this axis').isChecked()).toBe(true)
    expect(await panel.getByLabel('Number format').inputValue()).toBe('0%')
    expect(await panel.getByLabel('Show numbers in').inputValue()).toBe('125')
    await base.fill('0')
    await base.press('Enter')
    await until(() => base.inputValue(), '125')
    await base.fill('')
    await base.press('Enter')
    await until(async () => (await xml()).includes('<c:dispUnits>'), false, 10)
    expect(await base.inputValue()).toBe('')
    expect(await panel.getByLabel('Number format').inputValue()).not.toBe('0%')
  } finally { await site.close() }
}, 90_000)
