import { expect, it } from 'vitest'
import { sheetWith } from '../server/changed-in-office.ts'
import { cellsOf, saved, toCell, until } from './hands.ts'
import { Site } from './site.ts'

it('S04 moves a named range through the editor, then inserts, removes and restores its row [cap:SH-02]', async () => {
  const site = await Site.open({
    announced: {
      announced: {
        'edit spreadsheet moveAxes': '2026-12-20',
        'edit spreadsheet insertRows': '2026-12-20',
        'edit spreadsheet deleteRows': '2026-12-20',
        'edit spreadsheet setCells': '2026-12-20',
        'edit spreadsheet setName': '2026-12-20',
      },
      able: {},
    },
  })
  try {
    const { boss, shared } = await site.found()
    const id = await sheetWith(boss, 'Prices', [[1, 10, 20, 30]], shared)
    await boss.edit(id, [
      { edit: 'setName', name: 'Prices', means: 'Sheet1!C1:D1' },
      { edit: 'setCells', at: 'Sheet1!E1', values: [['=B1+SUM(Prices)']] },
    ])
    const { page } = await site.as(boss, '/files/' + id)
    await page.getByRole('grid').waitFor()
    await saved(page)
    const command = async (at: string, name: string) => {
      await toCell(page, at)
      await page.getByRole('button', { name: 'Insert and delete' }).click()
      await page.getByRole('menuitem', { name, exact: true }).click()
      await saved(page)
    }
    const read = (row: number) => cellsOf(boss, id, 'Sheet1!B' + row + ':E' + row)
    await command('C1:D1', 'Move columns left')
    await until(() => read(1), [[20, 30, 10, 60]])
    await command('A1', 'Insert rows above')
    await until(() => read(2), [[20, 30, 10, 60]])
    await command('A2', 'Delete rows')
    await until(() => read(2), [[null, null, null, null]])
    await page.keyboard.press('ControlOrMeta+z')
    await until(() => read(2), [[20, 30, 10, 60]])
    await saved(page)
    await page.reload()
    await page.getByRole('grid').waitFor()
    await saved(page)
    expect(await read(2)).toEqual([[20, 30, 10, 60]])
    expect(await cellsOf(boss, id, 'Prices')).toEqual([[20, 30]])
  } finally {
    await site.close()
  }
}, 120000)
