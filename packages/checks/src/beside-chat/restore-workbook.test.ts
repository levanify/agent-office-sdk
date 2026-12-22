import { expect, it } from 'vitest'
import { cellsIn, sheetWith } from '../server/changed-in-office.ts'
import { joins, numberIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('E07 U10 previews a stored workbook calculation and restores it as a new change [cap:SH-66]', async () => {
  const site = await Site.open()
  try {
    const team = await site.found()
    const { boss, shared } = team
    const mia = await joins(site.office, team, 'mia', 'editor')
    const id = await sheetWith(boss, 'Forecast', [[7, '=A1*6']], shared)
    const version = async () => numberIn(await boss.read(id, { what: 'outline' }))
    const prior = await version()
    await mia.edit(id, [{ edit: 'setCells', at: 'Sheet1!A1', values: [[8]] }])
    const current = await version()
    const cells = () => cellsIn(boss, id, 'Sheet1!A1:B1')
    expect(await cells()).toEqual([[8, 48]])
    const { page } = await site.as(boss, '/files/' + id, { width: 1360, height: 870 })
    await page.getByRole('grid').waitFor()
    await page.getByRole('button', { name: 'History', exact: true }).click()
    const history = page.getByRole('complementary', { name: 'History' })
    await history
      .getByRole('button', { name: /^More for/ })
      .nth(1)
      .click()
    await page.getByRole('menuitem', { name: 'Go back to this version' }).waitFor()
    const preview = page.getByRole('menuitem', { name: 'Preview this version' })
    expect(await preview.count()).toBe(1)
    await preview.click()
    const panel = page.getByRole('complementary', { name: 'Workbook version ' + prior })
    const table = panel.getByRole('table')
    await table.getByText('42', { exact: true }).waitFor()
    expect(await table.innerText()).toContain('=A1*6')
    expect(await version()).toBe(current)
    const address = panel.getByRole('textbox', { name: 'Workbook range' })
    const show = panel.getByRole('button', { name: 'Show range' })
    await address.fill('Missing!A1')
    await show.click()
    await panel.getByRole('alert').waitFor()
    expect(await table.count()).toBe(0)
    await address.fill('Sheet1!B1')
    await show.click()
    await table.getByText('42', { exact: true }).waitFor()
    expect(await table.getByRole('cell').count()).toBe(1)
    expect(await cells()).toEqual([[8, 48]])
    await panel.getByRole('button', { name: 'Restore this version' }).click()
    await page.getByRole('heading', { name: 'Go back to version ' + prior + '?' }).waitFor()
    await page.getByRole('button', { name: 'Go back', exact: true }).click()
    await until(version, current + 1)
    expect(await cells()).toEqual([[7, 42]])
    expect(await cellsIn(boss, id, 'Sheet1!B1', { revision: current })).toEqual([[48]])
    await page.reload()
    await page.getByRole('grid').waitFor()
    expect(await cells()).toEqual([[7, 42]])
  } finally {
    await site.close()
  }
}, 120000)
