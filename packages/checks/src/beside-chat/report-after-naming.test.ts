import { expect, it } from 'vitest'
import { saved, toCell, until } from './hands.ts'
import { marginReport, openReport } from './report-form.ts'

it('T12 checks a report right after a person has named its result [cap:SH-83]', async () => {
  const { site, boss, id, mcp } = await marginReport()
  try {
    await mcp.edit(id, [{ edit: 'setCells', at: 'Sheet1!C1', values: [['=A1*2']] }])
    const { page } = await site.as(boss, '/files/' + id)
    await page.getByRole('grid').waitFor()
    await toCell(page, 'C1')
    await page.getByLabel('Go to a cell or a name').click()
    await page.keyboard.press('ControlOrMeta+a')
    await page.keyboard.type('Twice')
    await page.keyboard.press('Enter')
    await until(async () => JSON.stringify(await mcp.read(id, { what: 'outline' })).includes('Twice'), true)
    const { dialog, check, results } = await openReport(page)
    await dialog.getByLabel('Revenue').fill('1600')
    await check.click({ timeout: 8000 })
    await until(
      results,
      expect.arrayContaining([
        ['Twice', '2400', '3200'],
        ['Margin', '400', '800'],
      ]),
    )
    expect(await dialog.getByRole('alert').count()).toBe(0)
    await dialog.getByRole('button', { name: 'Cancel' }).click()
    await saved(page)
  } finally {
    await site.close()
  }
}, 180000)
