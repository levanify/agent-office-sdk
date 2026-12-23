import { OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { given } from '../server/changed-in-office.ts'
import { overMcp } from '../server/over-mcp.ts'
import { agentOf, idIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('H03 H09 preserves a Word chart draft and blocks stale writes when the latest data has the same size or more rows [cap:DO-41]', async () => {
  const site = await Site.open()
  try {
    const { boss, shared } = await site.found()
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
    const field = page.getByRole('textbox', { name: 'Series 1, row 1', exact: true })
    await until(() => field.count(), 1, 8)
    expect(await field.inputValue(limit)).toBe('10')
    await field.fill('720', limit)
    const save = button('Use these numbers')
    expect(await save.isEnabled(limit)).toBe(true)
    const title = page.getByRole('region', { name: 'Chart', exact: true }).getByLabel('Title', { exact: true })
    await mcp.edit(id, [{ edit: 'setChartText', chart, title: 'Revised title' }])
    await until(() => title.inputValue(limit), 'Revised title', 8)
    expect(await save.isEnabled(limit)).toBe(true)
    expect(await field.inputValue(limit)).toBe('720')
    for (const count of [3, 4]) {
      const labels = ['2023', '2024', '2025', '2026'].slice(0, count),
        first = 800 + count
      await mcp.edit(id, [
        {
          edit: 'setChartData',
          chart,
          data: {
            labels,
            series: [
              { name: 'Series 1', values: [first, 14, 19, 23].slice(0, count) },
              { name: 'Series 2', values: [6, 7, 9, 11].slice(0, count) },
            ],
          },
        },
        { edit: 'setChartText', chart, title: 'Forecast ' + String(count) },
      ])
      await until(() => title.inputValue(limit), 'Forecast ' + String(count), 8)
      expect(await field.inputValue(limit)).toBe('720')
      expect(await save.isEnabled(limit)).toBe(false)
      const reload = button('Load current numbers')
      await reload.click(limit)
      await until(() => field.inputValue(limit), String(first), 8)
      await field.fill('720', limit)
      expect(await save.isEnabled(limit)).toBe(true)
    }
    expect(await read()).toContain('804')
    await save.click(limit)
    await until(read, expect.stringContaining('720'), 8)
    const saved = OfficePackage.open(await given(boss, id))
    const chartPath = saved.relations('word/document.xml').find((r) => r.type.endsWith('/chart'))?.target
    if (chartPath === undefined) throw Error('Word chart relationship missing')
    const dataPath = saved.relations(chartPath).find((r) => r.type.endsWith('/package'))?.target
    const data = dataPath === undefined ? undefined : saved.bytes(dataPath)
    if (!data) throw Error('Word chart workbook missing')
    const book = OfficePackage.open(data)
    const cells = book.paths
      .filter((p) => p.startsWith('xl/worksheets/') && p.endsWith('.xml'))
      .map((p) => book.text(p))
      .join('')
    for (const xml of [saved.text(chartPath), cells]) {
      expect(xml).toContain('>720<')
      expect(xml).toContain('>23<')
      expect(xml).not.toContain('>804<')
    }
  } finally {
    await site.close()
  }
}, 180000)
