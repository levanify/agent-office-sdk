import { expect, it } from 'vitest'
import { chartInFile } from '../charts/uploaded-chart.ts'
import { given } from '../server/changed-in-office.ts'
import { overHttp } from '../server/over-http.ts'
import { overMcp } from '../server/over-mcp.ts'
import { agentOf, idIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'
import { OfficePackage } from '@office/ooxml'

it('H14 offers a box snapshot in the grid and keeps its quartiles after an agent edit to the sample [cap:SH-58] [cap:CMD-SPREADSHEET-ADD-CHART]', async () => {
  const site = await Site.open({
    announced: {
      announced: { 'edit spreadsheet setCells': '2026-12-20', 'edit spreadsheet addChart': '2026-12-20' },
      able: {},
    },
  })
  try {
    const { boss, shared } = await site.found(),
      auth = await agentOf(boss)
    const http = overHttp(auth, site.address).caller,
      mcp = overMcp(auth, site.address)
    const id = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Results', in: shared }))
    await http.edit(id, [{ edit: 'setCells', at: 'Sheet1!A1', values: [[1, 4, 3, 5, 20, 2, 6]] }])
    const { page } = await site.as(boss, '/files/' + id)
    await page.getByRole('grid').waitFor()
    await page.getByRole('button', { name: 'Insert and delete', exact: true }).click({ timeout: 8000 })
    await page.getByRole('menuitem', { name: /^Chart/ }).click({ timeout: 8000 })
    const dialog = page.getByRole('dialog', { name: 'Add a chart' }),
      kind = dialog.getByLabel('Kind')
    await kind.waitFor({ timeout: 8000 })
    expect(await kind.getByRole('option').allTextContents()).toContain('Box and whisker')
    await kind.selectOption({ label: 'Box and whisker' })
    expect(await dialog.innerText()).toContain('snapshot')
    const cells = dialog.getByLabel('Sample cells'),
      add = dialog.getByRole('button', { name: 'Add', exact: true })
    await cells.fill('A1:G2')
    expect(await add.isDisabled()).toBe(true)
    await cells.fill('A1:G1')
    await dialog.getByLabel('Median rule').selectOption('include')
    await add.click()
    await until(
      async () => OfficePackage.open(await given(boss, id)).paths.some((p) => /^xl\/charts\/chart\d+\.xml$/.test(p)),
      true,
      10,
    )
    const read = async () => {
      const { plot } = chartInFile.sheet(await given(boss, id), 'Sheet1!Chart 1').chart().spec
      if (plot.kind !== 'dots') throw new Error('Missing distribution')
      return plot.series.map((s) => s.y.values)
    }
    const first = await read()
    expect(first[0]).toEqual([2.5, 2.5, 5.5, 5.5, 2.5])
    expect(first.at(-1)).toEqual([20])
    await mcp.edit(id, [{ edit: 'setCells', at: 'Sheet1!E1', values: [[100]] }])
    expect(await read()).toEqual(first)
  } finally {
    await site.close()
  }
}, 90000)
