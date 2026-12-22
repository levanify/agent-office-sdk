import { expect, it } from 'vitest'
import { overHttp } from '../server/over-http.ts'
import { overMcp } from '../server/over-mcp.ts'
import { agentOf, idIn } from '../server/test-office.ts'
import { cellsOf, saved, until } from './hands.ts'
import { Site } from './site.ts'

it('S11 changes a filtered summary between parent shares, running totals and tied ranks by keyboard [cap:SH-51]', async () => {
  const site = await Site.open({
    announced: {
      announced: { 'edit spreadsheet setCells': '2026-12-20', 'edit spreadsheet setPivot': '2026-12-20' },
      able: {},
    },
  })
  try {
    const { boss, shared } = await site.found()
    const auth = await agentOf(boss)
    const http = overHttp(auth, site.address).caller
    const mcp = overMcp(auth, site.address)
    const id = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Revenue', in: shared }))
    const at = 'Sheet1!F2'
    await http.edit(id, [
      {
        edit: 'setCells',
        at: 'Sheet1!A1',
        values: [
          ['Team', 'Quarter', 'Sales', 'Open'],
          ['A', 'Q1', 4, true],
          ['A', 'Q2', 6, true],
          ['B', 'Q1', 4, true],
          ['B', 'Q2', 6, true],
          ['C', 'Q1', 2, true],
          ['C', 'Q2', 3, true],
          ['B', 'Q2', 100, false],
        ],
      },
      {
        edit: 'setPivot',
        at,
        source: 'Sheet1!A1:D8',
        rows: 'Team',
        columns: 'Quarter',
        values: 'Sales',
        aggregate: 'sum',
        filter: { field: 'Open', members: [true] },
      },
    ])
    const { page } = await site.as(boss, '/files/' + id)
    await page.getByRole('grid').waitFor()
    await saved(page)
    await page.getByRole('button', { name: 'Insert and delete', exact: true }).click()
    expect(await page.getByRole('menuitem', { name: /^Table/ }).count()).toBe(0)
    const open = page.getByRole('menuitem', { name: 'Pivot table', exact: true })
    expect(await open.count()).toBe(1)
    await open.click()
    expect(await page.getByRole('button', { name: 'Make a table of these cells' }).count()).toBe(0)
    expect(await page.getByRole('button', { name: /^Turn .* into plain cells/ }).count()).toBe(0)
    const panel = page.getByRole('region', { name: 'Pivot tables' })
    const target = 'Sheet1!G4:I7'
    const inspect = () => cellsOf(mcp, id, target)
    const change = async (label: string, expected: readonly (readonly (number | null)[])[]) => {
      const selector = panel.getByRole('combobox', { name: 'Show values as' })
      if (!(await selector.isVisible())) await panel.getByText('Analyze ' + at, { exact: true }).press('Enter')
      await selector.selectOption({ label })
      await panel.getByRole('button', { name: 'Apply analysis' }).press('Enter')
      await until(inspect, expected, 10)
      expect(await cellsOf(http, id, target)).toEqual(expected)
    }
    await change('Share of row', [
      [0.4, 0.6, 1],
      [0.4, 0.6, 1],
      [0.4, 0.6, 1],
      [0.4, 0.6, 1],
    ])
    const running = [
      [4, 10, 10],
      [4, 10, 10],
      [2, 5, 5],
      [10, 25, 25],
    ]
    await change('Running total across columns', running)
    const ranks = [
      [1, 1, 1],
      [1, 1, 1],
      [3, 3, 3],
      [null, null, null],
    ]
    await change('Rank in column', ranks)
    await page.getByRole('button', { name: /^Undo \(/ }).click()
    await until(inspect, running, 10)
    await page.getByRole('button', { name: /^Redo \(/ }).click()
    await until(inspect, ranks, 10)
  } finally {
    await site.close()
  }
}, 120_000)
