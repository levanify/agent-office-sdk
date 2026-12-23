import { expect, it } from 'vitest'
import { cellsIn, sheetWith } from '../server/changed-in-office.ts'
import { joins, numberIn } from '../server/test-office.ts'
import { Site } from './site.ts'

it('U10 S12 follows a sorted workbook value to two authors without disturbing the live cell [cap:SH-68]', async () => {
  const site = await Site.open()
  try {
    const team = await site.found(),
      { boss, shared } = team
    const mia = await joins(site.office, team, 'mia', 'editor')
    const id = await sheetWith(
      boss,
      'Sales',
      [
        ['Region', 'Sales'],
        ['West', 15],
        ['East', 12],
      ],
      shared,
    )
    await mia.edit(id, [{ edit: 'setCells', at: 'Sheet1!B2', values: [[42]] }])
    await boss.edit(id, [{ edit: 'sort', range: 'Sheet1!A1:B3', by: [{ column: 'Region' }] }])
    const current = numberIn(await boss.read(id))
    const { page } = await site.as(boss, '/files/' + id, { width: 1360, height: 880 })
    await page.getByRole('grid').waitFor()
    await page.getByRole('button', { name: 'History', exact: true }).click()
    const panel = page.getByRole('complementary', { name: 'History' })
    await panel
      .getByRole('button', { name: /^More for/ })
      .first()
      .waitFor()
    const show = panel.getByRole('button', { name: 'Cell history' })
    expect(await show.count()).toBe(1)
    await show.click()
    const detail = page.getByRole('complementary', { name: 'Cell history' })
    const input = detail.getByRole('textbox', { name: 'Cell address' })
    const read = detail.getByRole('button', { name: 'Show changes' })
    await input.fill('Sheet1!A1:B3')
    await read.click()
    await detail.getByRole('alert').waitFor()
    await input.fill('Sheet1!B3')
    await read.click()
    const changes = detail.getByRole('listitem')
    await changes.first().getByText('42', { exact: true }).waitFor()
    expect(await changes.count()).toBe(2)
    expect(await changes.first().innerText()).toContain('mia')
    expect(await changes.first().innerText()).toContain('Sheet1!B2')
    expect(await changes.last().innerText()).toContain('boss')
    expect(await changes.last().innerText()).toContain('15')
    await detail.getByRole('button', { name: 'Back to the history' }).click()
    await panel
      .getByRole('button', { name: /^More for/ })
      .first()
      .waitFor()
    expect(numberIn(await boss.read(id))).toBe(current)
    expect(await cellsIn(boss, id, 'Sheet1!B3')).toEqual([[42]])
  } finally {
    await site.close()
  }
}, 120000)
