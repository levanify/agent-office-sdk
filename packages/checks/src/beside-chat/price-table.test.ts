import { OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { given } from '../server/changed-in-office.ts'
import { overHttp } from '../server/over-http.ts'
import { agentOf, idIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('H04 H14 draws a candlestick from a short table of prices with the choices that the sheet dialog starts with [cap:SH-55]', async () => {
  const site = await Site.open({
    announced: {
      announced: { 'edit spreadsheet setCells': '2026-12-20', 'edit spreadsheet addChart': '2026-12-20' },
      able: {},
    },
  })
  try {
    const { boss, shared } = await site.found(),
      http = overHttp(await agentOf(boss), site.address).caller,
      id = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Prices', in: shared }))
    const rows = [
      ['Day', 'Open', 'High', 'Low', 'Close'],
      ['Mon', 10, 16, 9, 14],
      ['Tue', 14, 15, 8, 9],
      ['Wed', 9, 13, 7, 12],
    ]
    await http.edit(id, [{ edit: 'setCells', at: 'Sheet1!A1', values: rows }])
    const chart = async (): Promise<string> => {
      const file = OfficePackage.open(await given(boss, id))
      return file.text(file.paths.find((p) => /^xl\/charts\/chart\d+\.xml$/.test(p)) ?? '') ?? ''
    }
    const { page } = await site.as(boss, `/files/${id}`)
    await page.getByRole('grid').waitFor()
    await page.getByRole('button', { name: 'Insert and delete', exact: true }).click({ timeout: 8000 })
    await page.getByRole('menuitem', { name: /^Chart/ }).click({ timeout: 8000 })
    const dialog = page.getByRole('dialog', { name: 'Add a chart' })
    await dialog.getByLabel('Kind').selectOption('candlestick', { timeout: 8000 })
    await dialog.getByRole('button', { name: 'Add', exact: true }).click()
    await until(chart, expect.stringContaining('<c:stockChart>'), 12)
    expect(await chart()).toMatch(/B\$2:\$?B\$4.*C\$2:\$?C\$4.*D\$2:\$?D\$4.*E\$2:\$?E\$4/s)
  } finally {
    await site.close()
  }
}, 90_000)
