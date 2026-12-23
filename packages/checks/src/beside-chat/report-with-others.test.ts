import { expect, it } from 'vitest'
import { cellsIn } from '../server/changed-in-office.ts'
import { saved, until } from './hands.ts'
import { marginReport, openReport } from './report-form.ts'

it('T12 asks before a report replaces a value that a colleague changed while the form was open [cap:SH-83]', async () => {
  const { site, boss, id, http, mcp } = await marginReport()
  try {
    const { page, problems } = await site.as(boss, '/files/' + id),
      { dialog, run } = await openReport(page),
      revenue = dialog.getByLabel('Revenue'),
      asked = dialog.getByRole('alert').getByText('Revenue changed in the workbook', { exact: false }),
      colleague = async (value: number) => {
        await mcp.edit(id, [{ edit: 'setCells', at: 'Sheet1!A1', values: [[value]] }])
      }
    await revenue.fill('1600')
    expect(await run.isDisabled()).toBe(false)
    await colleague(1300)
    await until(() => run.isDisabled(), true, 15)
    expect(await asked.textContent()).toContain('1300')
    await dialog.getByRole('button', { name: 'Use 1300' }).click({ timeout: 8000 })
    expect([await revenue.inputValue(), await asked.count(), await run.isDisabled()]).toEqual(['1300', 0, true])

    await revenue.fill('1600')
    expect([await asked.count(), await run.isDisabled()]).toEqual([0, false])
    await colleague(1250)
    await until(() => run.isDisabled(), true, 15)
    await dialog.getByRole('button', { name: 'Keep 1600' }).click({ timeout: 8000 })
    await run.click({ timeout: 8000 })
    await until(() => cellsIn(http, id, 'Report!A1:C1'), [[800, 0.5, 'North region']])
    await saved(page)
    await page.keyboard.press('ControlOrMeta+z')
    await until(() => cellsIn(http, id, 'Sheet1!A1:B1'), [[1250, 800]])
    expect(problems).toEqual([])
  } finally {
    await site.close()
  }
}, 120_000)
it('T12 writes 64 inputs as one change, keeps newer values of others and refuses a 65th [cap:SH-83]', async () => {
  const { site, boss, id, http, mcp } = await marginReport()
  try {
    const count = 65,
      numbers = (from: number) => Array.from({ length: count }, (_, i) => [from + i]),
      name = (i: number) => `Input_${String(i + 1).padStart(2, '0')}`
    await http.edit(id, [
      { edit: 'addSheet', name: 'Many' },
      { edit: 'setCells', at: 'Many!A1', values: numbers(1) },
      { edit: 'setCells', at: 'Many!C1', values: [['=SUM(A1:A65)']] },
      ...numbers(0).map((_, i) => ({ edit: 'setName', name: name(i), means: `Many!A${i + 1}` })),
    ])
    const { page, problems } = await site.as(boss, '/files/' + id),
      { dialog, run } = await openReport(page)
    for (let i = 0; i < count; i++) await dialog.getByLabel(name(i)).fill(String(1001 + i))
    await dialog.getByRole('alert').getByText('Change at most 64 inputs in one report').waitFor({ timeout: 8000 })
    expect(await run.isDisabled()).toBe(true)
    await dialog.getByLabel(name(64)).fill('65')
    await mcp.edit(id, [{ edit: 'setCells', at: 'Sheet1!B1', values: [[900]] }])
    await until(() => dialog.getByLabel('Cost').inputValue(), '900', 15)
    const before = Number((await mcp.read(id))['revision'])
    await run.click({ timeout: 8000 })
    const total = (64 * (1001 + 1064)) / 2 + 65
    await until(() => cellsIn(http, id, 'Many!C1'), [[total]])
    expect((await mcp.read(id))['revision']).toBe(before + 1)
    expect(await cellsIn(http, id, 'Sheet1!A1:B1')).toEqual([[1200, 900]])
    await saved(page)
    await page.keyboard.press('ControlOrMeta+z')
    await until(() => cellsIn(http, id, 'Many!A1:A65'), numbers(1))
    expect(await cellsIn(http, id, 'Sheet1!B1')).toEqual([[900]])
    expect(problems).toEqual([])
  } finally {
    await site.close()
  }
}, 120_000)
it('T12 keeps a value that a colleague saved while the report was run without a connection [cap:SH-83]', async () => {
  const { site, boss, id, http, mcp } = await marginReport()
  try {
    const { page, context } = await site.as(boss, '/files/' + id),
      { dialog, run } = await openReport(page)
    await dialog.getByLabel('Revenue').fill('1600')
    await context.setOffline(true)
    await mcp.edit(id, [{ edit: 'setCells', at: 'Sheet1!A1', values: [[1350]] }])
    await run.click({ timeout: 8000 })
    await page
      .getByText(/^Offline/)
      .first()
      .waitFor({ timeout: 15000 })
    expect(await cellsIn(http, id, 'Sheet1!A1')).toEqual([[1350]])
    await context.setOffline(false)
    await page
      .getByText(/changed/i)
      .first()
      .waitFor({ timeout: 45000 })
    expect(await cellsIn(http, id, 'Sheet1!A1')).toEqual([[1350]])
  } finally {
    await site.close()
  }
}, 120_000)
