import { expect, it } from 'vitest'
import { cellsIn, sheetWith } from '../server/changed-in-office.ts'
import { joins, numberIn } from '../server/test-office.ts'
import { Site } from './site.ts'

it('E09 E07 previews one grouped revision with explicit bounds and prevents restoring over intervening work [cap:SH-66]', async () => {
  const site = await Site.open()
  try {
    const team = await site.found(),
      { boss, shared } = team
    const mia = await joins(site.office, team, 'mia', 'editor')
    const id = await sheetWith(
      boss,
      'Budget',
      Array.from({ length: 21 }, (_, r) => Array.from({ length: 13 }, (_, c) => r * 13 + c)),
      shared,
    )
    const prior = numberIn(await boss.read(id, { what: 'outline' }))
    const next = await boss.edit(id, [{ edit: 'setCells', at: 'Sheet1!A1', values: [[321]] }])
    const { page } = await site.as(boss, '/files/' + id, { width: 1360, height: 870 })
    await page.getByRole('grid').waitFor()
    await page.getByRole('button', { name: 'History', exact: true }).click()
    const history = page.getByRole('complementary', { name: 'History' })
    await history.getByRole('button', { expanded: false }).first().click()
    await history.getByRole('button', { name: 'Take back', exact: true }).first().waitFor()
    const preview = history.getByRole('button', { name: 'Preview version ' + prior, exact: true })
    expect(await preview.count()).toBe(1)
    await preview.click()
    const panel = page.getByRole('complementary', { name: 'Workbook version ' + prior })
    await panel.getByRole('table').waitFor()
    expect(await panel.getByRole('row').count()).toBe(20)
    expect(await panel.getByRole('cell').count()).toBe(240)
    await panel.getByText(/narrower range/).waitFor()
    const after = await mia.edit(id, [{ edit: 'setCells', at: 'Sheet1!B1', values: [[432]] }])
    expect(numberIn(after)).toBe(numberIn(next) + 1)
    await panel.getByRole('button', { name: 'Restore this version' }).click()
    await page.getByRole('heading', { name: 'The file has changed while you were looking' }).waitFor()
    expect(await page.getByRole('button', { name: 'Go back', exact: true }).count()).toBe(0)
    await page.getByRole('button', { name: 'See what changed' }).click()
    await page.getByRole('complementary', { name: 'What changed' }).getByText('432', { exact: true }).first().waitFor()
    expect(await cellsIn(boss, id, 'Sheet1!A1:B1')).toEqual([[321, 432]])
    expect(numberIn(await boss.read(id, { what: 'outline' }))).toBe(numberIn(after))
  } finally {
    await site.close()
  }
}, 120000)
