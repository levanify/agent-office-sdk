import { expect, it } from 'vitest'
import { sheetWith } from '../server/changed-in-office.ts'
import { overMcp } from '../server/over-mcp.ts'
import { agentOf, idIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('H03 H09 prevents overwriting a different sheet binding with identical displayed numbers [cap:DO-41]', async () => {
  const site = await Site.open()
  try {
    const { boss, shared } = await site.found()
    const numbers = [
      ['Quarter', 'Revenue'],
      ['Q1', 15],
      ['Q2', 26],
    ]
    await sheetWith(boss, 'First budget', numbers, shared)
    const second = await sheetWith(boss, 'Second budget', numbers, shared)
    const id = idIn(await boss.do('create', { type: 'document', title: 'Orders by market', in: shared }))
    const agent = await agentOf(boss),
      mcp = overMcp(agent, site.address)
    const { page } = await site.as(boss, '/files/' + id, { width: 1640, height: 980 })
    const limit = { timeout: 8000 }
    const button = (name: string) => page.getByRole('button', { name, exact: true })
    await button('Insert').click(limit)
    await page.getByRole('menuitem', { name: 'Chart', exact: true }).click(limit)
    const dialog = page.getByRole('dialog', { name: 'Add a chart' })
    await dialog.getByLabel('Kind').selectOption('column', limit)
    await dialog.getByLabel('Title').fill('Annual orders', limit)
    await dialog.getByRole('button', { name: 'Add', exact: true }).click(limit)
    await dialog.waitFor({ ...limit, state: 'hidden' })
    const chart = 'chart 1',
      read = async () => JSON.stringify(await agent.read(id, { what: 'object', place: chart }))
    await until(read, expect.stringContaining('Annual orders'), 8)
    await button('Take them from a spreadsheet').click(limit)
    const link = page.getByRole('dialog', { name: 'Take the numbers from a spreadsheet' })
    await link.getByLabel('Find a spreadsheet').fill('First budget', limit)
    await link.getByRole('button', { name: 'Find', exact: true }).click(limit)
    await link
      .getByRole('combobox', { name: 'Spreadsheet', exact: true })
      .selectOption({ label: 'First budget' }, limit)
    const range = 'Sheet1!A1:B3'
    await link.getByLabel('Cells with the labels and the numbers').fill(range, limit)
    await link.getByRole('button', { name: 'Link', exact: true }).click(limit)
    const field = page.getByRole('textbox', { name: 'Revenue, row 1', exact: true })
    await until(() => field.count(), 1, 8)
    expect(await field.inputValue(limit)).toBe('15')
    await until(read, expect.stringContaining('Q1'), 8)
    await field.fill('123', limit)
    const save = button('Use these numbers')
    expect(await save.isEnabled(limit)).toBe(true)
    await mcp.edit(id, [
      { edit: 'setChartData', chart, data: { artifact: second, range, seriesIn: 'columns' } },
      { edit: 'setChartText', chart, title: 'Second source' },
    ])
    const title = page.getByRole('region', { name: 'Chart', exact: true }).getByLabel('Title', { exact: true })
    await until(() => title.inputValue(limit), 'Second source', 8)
    expect(await field.inputValue(limit)).toBe('123')
    expect(await save.isEnabled(limit)).toBe(false)
    await button('Load current numbers').click(limit)
    await until(() => field.inputValue(limit), '15', 8)
    await boss.edit(second, [{ edit: 'setCells', at: 'Sheet1!B2', values: [[91]] }])
    await mcp.edit(id, [{ edit: 'updateLinks', links: [chart] }])
    await until(() => field.inputValue(limit), '91', 8)
    expect(await read()).toContain('91')
  } finally {
    await site.close()
  }
}, 180000)
