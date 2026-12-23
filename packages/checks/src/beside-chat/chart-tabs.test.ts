import { expect, it } from 'vitest'
import { given } from '../server/changed-in-office.ts'
import { overHttp } from '../server/over-http.ts'
import { overMcp } from '../server/over-mcp.ts'
import { agentOf, idIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'
import { OfficePackage } from '@office/ooxml'

async function moveControl(limited: boolean) {
  const site = await Site.open({
    announced: {
      announced: limited
        ? {
            'edit spreadsheet setCells': '2026-12-20',
            'edit spreadsheet addChart': '2026-12-20',
          }
        : {},
      able: {},
    },
  })
  try {
    const { boss, shared } = await site.found(),
      auth = await agentOf(boss)
    const http = overHttp(auth, site.address).caller,
      mcp = overMcp(auth, site.address)
    const id = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Results', in: shared }))
    const values = [
      ['Month', 'Sales'],
      ['May', 12],
      ['June', 18],
      ['July', 30],
    ]
    await http.edit(id, [
      { edit: 'setCells', at: 'Sheet1!A1', values },
      { edit: 'addChart', on: 'Sheet1!E2', kind: 'line', title: 'Sales', data: { range: 'Sheet1!A1:B4' } },
    ])
    const { page } = await site.as(boss, '/files/' + id)
    const grid = await page.getByRole('grid').boundingBox()
    if (grid === null) throw new Error('Missing grid')
    await page.mouse.dblclick(grid.x + 34 + 4 * 64 + 40, grid.y + 120)
    await page.getByRole('region', { name: 'Series', exact: true }).waitFor({ timeout: 8000 })
    const button = page.getByRole('button', { name: 'Move to chart tab', exact: true })
    if (limited) {
      expect(await button.count()).toBe(0)
      return await page.getByRole('tab').allInnerTexts()
    }
    expect(await button.count()).toBe(1)
    await button.click()
    const chart = page.getByRole('img', { name: 'Chart 1', exact: true })
    await chart.waitFor({ timeout: 8000 })
    expect(await page.getByRole('grid').count()).toBe(0)
    expect(await page.getByRole('tab').allInnerTexts()).toEqual(['Sheet1', 'Chart1'])
    await mcp.edit(id, [{ edit: 'setCells', at: 'Sheet1!B3', values: [[73]] }])
    await until(
      async () => {
        const file = OfficePackage.open(await given(boss, id))
        return (
          file.text(file.paths.find((p) => /^xl\/charts\/chart\d+.xml$/.test(p)) ?? '')?.includes('<c:v>73</c:v>') ??
          false
        )
      },
      true,
      10,
    )
    await page.getByRole('tab', { name: 'Sheet1', exact: true }).click()
    await page.getByRole('grid').waitFor({ timeout: 8000 })
    await page.getByRole('tab', { name: 'Chart1', exact: true }).click()
    expect(await chart.isVisible()).toBe(true)
    return await page.getByRole('tab').allInnerTexts()
  } finally {
    await site.close()
  }
}
it('H14 S09 moves a chart through the editor on a host advertising all available commands [cap:SH-57]', async () => {
  expect(await moveControl(false)).toEqual(['Sheet1', 'Chart1'])
}, 90000)
it('H14 S09 hides the move control on a host advertising only cell edits and chart creation [cap:SH-57]', async () => {
  expect(await moveControl(true)).toEqual(['Sheet1'])
}, 90000)
