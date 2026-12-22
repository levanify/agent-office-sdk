import { OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { overHttp } from '../server/over-http.ts'
import { overMcp } from '../server/over-mcp.ts'
import { agentOf, idIn } from '../server/test-office.ts'
import { WorkingAgent } from '../server/working-agent.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('H14 edits both chart error ranges in the grid and reloads the binding after agent source changes [cap:SH-60] [cap:CMD-SPREADSHEET-SET-SERIES]', async () => {
  const site = await Site.open({
    announced: {
      announced: {
        'edit spreadsheet setSeries': '2026-12-20',
        'edit spreadsheet setCells': '2026-12-20',
        'edit spreadsheet addChart': '2026-12-20',
      },
      able: {},
    },
  })
  try {
    const { boss, shared } = await site.found(),
      auth = await agentOf(boss),
      http = overHttp(auth, site.address).caller,
      mcp = overMcp(auth, site.address)
    const id = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Sales chart', in: shared })),
      agent = new WorkingAgent(auth)
    const xml = async (): Promise<string> => {
      const file = OfficePackage.open(await agent.bytesOf(await agent.does('download', { id, format: 'office' })))
      return file.text(file.paths.find((p) => /^xl\/charts\/chart\d+\.xml$/.test(p)) ?? '') ?? ''
    }
    const values = [
      ['Month', 'Sales', 'High', 'Low'],
      ['May', 12, 8, 3],
      ['June', 18, 2, 1],
      ['July', 30, 10, 7],
    ]
    await http.edit(id, [
      { edit: 'setCells', at: 'Sheet1!A1', values },
      { edit: 'addChart', on: 'Sheet1!E2', kind: 'line', title: 'Sales', data: { range: 'Sheet1!A1:B4' } },
    ])
    const { page } = await site.as(boss, `/files/${id}`)
    const panel = page.getByRole('region', { name: 'Series', exact: true })
    const mode = panel.getByRole('combobox', { name: 'Error bars' })
    const show = async () => {
      const grid = await page.getByRole('grid').boundingBox()
      if (grid === null) throw new Error('No grid')
      await page.mouse.dblclick(grid.x + 34 + 4 * 64 + 40, grid.y + 120)
      await mode.waitFor({ timeout: 8000 })
    }
    await show()
    expect(await mode.getByRole('option').allTextContents()).toContain('Cell ranges')
    await mode.selectOption({ label: 'Cell ranges' })
    const plus = panel.getByLabel('Plus range', { exact: true }),
      minus = panel.getByLabel('Minus range', { exact: true })
    await plus.fill('Sheet1!C2:C4')
    const apply = panel.getByRole('button', { name: 'Apply error bars' })
    expect(await apply.isDisabled()).toBe(true)
    await minus.fill('Sheet1!D2:D4')
    await apply.click()
    await until(xml, expect.stringContaining('Sheet1!$C$2:$C$4'), 10)
    expect(await xml()).toContain('Sheet1!$D$2:$D$4')
    await mcp.edit(id, [{ edit: 'setCells', at: 'Sheet1!C3', values: [[27]] }])
    expect(await xml()).toMatch(/<c:plus>.*<c:v>27<\/c:v>.*<\/c:plus>/s)
    await page.reload()
    await show()
    expect(await plus.inputValue()).toBe('Sheet1!$C$2:$C$4')
    expect(await minus.inputValue()).toBe('Sheet1!$D$2:$D$4')
    await mode.selectOption('none')
    await apply.click()
    await until(xml, expect.not.stringContaining('<c:errBars'), 10)
  } finally {
    await site.close()
  }
}, 90_000)
