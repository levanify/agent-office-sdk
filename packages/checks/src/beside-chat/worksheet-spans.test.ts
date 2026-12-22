import { expect, it } from 'vitest'
import { cellsIn, sheetWith } from '../server/changed-in-office.ts'
import { joins } from '../server/test-office.ts'
import { saved, toCell, until } from './hands.ts'
import { Site } from './site.ts'

it('S29 reviews merge losses by row, discards stale approval and restores every displaced value in the editor [cap:SH-04]', async () => {
  const site = await Site.open({
    announced: {
      announced: { 'edit spreadsheet mergeCells': '2026-12-20', 'edit spreadsheet setCells': '2026-12-20' },
      able: {},
    },
  })
  try {
    const team = await site.found(),
      { boss, shared } = team
    const other = await joins(site.office, team, 'lee', 'editor')
    const id = await sheetWith(
      boss,
      'Regions',
      [
        [null, 'West'],
        ['East', 10],
      ],
      shared,
    )
    const { page } = await site.as(boss, '/files/' + id, { width: 1800, height: 960 })
    const table = () => cellsIn(boss, id, 'Sheet1!A1:B2')
    const dialog = page.getByRole('dialog', { name: 'Merge cells', exact: true })
    const open = async () => {
      await page.getByRole('grid').waitFor()
      await saved(page)
      await toCell(page, 'A1:B2')
      await page.getByRole('button', { name: 'Merge cells', exact: true }).click()
      await until(() => dialog.count(), 1, 5)
    }
    const mode = dialog.getByLabel('Merge method')
    const approve = dialog.getByRole('checkbox', { name: 'Allow these moves and removals' })
    const apply = dialog.getByRole('button', { name: 'Merge', exact: true })
    await open()
    expect(await dialog.getByRole('row').filter({ hasText: 'West' }).innerText()).toContain('Move B1 to A1')
    expect(await dialog.getByRole('row').filter({ hasText: 'East' }).innerText()).toContain('Remove A2')
    expect(await apply.isDisabled()).toBe(true)
    await approve.check()
    await mode.selectOption('across')
    expect(await approve.isChecked()).toBe(false)
    expect(await dialog.getByText('Remove A2', { exact: true }).count()).toBe(0)
    expect(await dialog.getByRole('row').filter({ hasText: '10' }).innerText()).toContain('Remove B2')
    await approve.check()
    await other.edit(id, [{ edit: 'setCells', at: 'Sheet1!B2', values: [[20]] }])
    await until(() => apply.isDisabled(), true)
    await dialog.getByRole('button', { name: 'Cancel' }).click()
    expect(await table()).toEqual([
      [null, 'West'],
      ['East', 20],
    ])
    await open()
    await mode.selectOption('across')
    expect(await dialog.getByRole('row').filter({ hasText: '20' }).innerText()).toContain('Remove B2')
    await approve.check()
    await apply.click()
    await until(table, [
      ['West', null],
      ['East', null],
    ])
    await saved(page)
    await page.keyboard.press('ControlOrMeta+z')
    await until(table, [
      [null, 'West'],
      ['East', 20],
    ])
    await saved(page)
    await page.reload()
    await page.getByRole('grid').waitFor()
    expect(await table()).toEqual([
      [null, 'West'],
      ['East', 20],
    ])
  } finally {
    await site.close()
  }
}, 120000)
