import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { overHttp } from '../server/over-http.ts'
import { overMcp } from '../server/over-mcp.ts'
import { agentOf, idIn, listIn } from '../server/test-office.ts'
import { cellsOf, saved, until } from './hands.ts'
import { Site } from './site.ts'

it('S11 S13 connects two summaries and a chart, selects one member, undoes, redoes and clears in the editor [cap:SH-52] [cap:CMD-SPREADSHEET-SET-PIVOT]', async () => {
  const announced = Object.fromEntries(
    ['setCells', 'setTable', 'setPivot', 'addChart'].map((name) => ['edit spreadsheet ' + name, '2026-12-20']),
  )
  const site = await Site.open({ announced: { announced, able: {} } })
  try {
    const { boss, shared } = await site.found(),
      auth = await agentOf(boss),
      http = overHttp(auth, site.address).caller,
      mcp = overMcp(auth, site.address)
    const id = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Sales', in: shared }))
    const owner = 'Sheet1!F2',
      linked = 'Sheet1!L2',
      chart = 'Sheet1!Trend'
    const report = {
      edit: 'setPivot',
      at: owner,
      source: 'Sheet1!A1:D5',
      rows: 'Team',
      columns: 'Period',
      values: 'Sales',
    }
    const values = [
      ['Team', 'Period', 'Sales', 'Channel'],
      ['West', 'Q1', 8, 'Open'],
      ['West', 'Q2', 5, 'Open'],
      ['East', 'Q1', 7, 'Closed'],
      ['East', 'Q2', 9, 'Closed'],
    ]
    await http.edit(id, [
      { edit: 'setCells', at: 'Sheet1!A1', values },
      { ...report, aggregate: 'count' },
      { ...report, at: linked },
      {
        edit: 'addChart',
        name: 'Trend',
        on: 'Sheet1!F10',
        kind: 'column',
        title: 'Sales',
        data: { range: 'Sheet1!L3:N5' },
      },
    ])
    const { page } = await site.as(boss, '/files/' + id)
    await page.setViewportSize({ width: 1440, height: 1100 })
    const open = async (at: string) => {
      await page.getByRole('grid').waitFor()
      await saved(page)
      const heading = page.getByText('Analyze ' + at, { exact: true })
      if (!(await heading.isVisible())) {
        await page.getByRole('button', { name: 'Insert and delete', exact: true }).click({ timeout: 5000 })
        await page.getByRole('menuitem', { name: /^Table/ }).click({ timeout: 5000 })
      }
      await heading.click({ timeout: 5000 })
      return heading.locator('..')
    }
    const observe = async (filtered: boolean) => {
      const row = filtered ? '5' : '6'
      await until(() => cellsOf(http, id, 'Sheet1!I6'), [[filtered ? null : 4]], 10)
      expect(await cellsOf(http, id, 'Sheet1!I' + row)).toEqual([[filtered ? 2 : 4]])
      expect(await cellsOf(mcp, id, 'Sheet1!O' + row)).toEqual([[filtered ? 13 : 29]])
      const drawing = listIn(
        await mcp.read(id, { what: 'outline', place: chart }),
        'outline',
        Schema.Struct({ title: Schema.String }),
      )[0]?.title
      expect(drawing).toContain('West | 8 | 5')
      expect(drawing?.includes('East | 7 | 9')).toBe(!filtered)
      expect(drawing).not.toContain('Grand Total')
    }
    const follow = await open(linked)
    await follow.getByRole('combobox', { name: 'Use filters from' }).selectOption(owner)
    await follow.getByRole('combobox', { name: 'Linked chart' }).selectOption(chart)
    await follow.getByRole('button', { name: 'Apply analysis' }).click()
    const control = await open(owner)
    expect(await control.getByText('Filters also apply to ' + linked).isVisible()).toBe(true)
    await control.getByRole('combobox', { name: 'Filter field' }).selectOption('Channel')
    await control.getByRole('checkbox', { name: '"Open"', exact: true }).press('Space')
    await control.getByRole('button', { name: 'Apply analysis' }).click()
    await observe(true)
    await page.getByRole('button', { name: /^Undo \(/ }).click()
    await observe(false)
    await page.getByRole('button', { name: /^Redo \(/ }).click()
    await observe(true)
    await page.reload()
    const again = await open(owner)
    expect(await again.getByRole('checkbox', { name: '"Open"', exact: true }).isChecked()).toBe(true)
    await again.getByRole('combobox', { name: 'Filter field' }).selectOption({ label: 'All' })
    await again.getByRole('button', { name: 'Apply analysis' }).click()
    await observe(false)
  } finally {
    await site.close()
  }
}, 120000)
