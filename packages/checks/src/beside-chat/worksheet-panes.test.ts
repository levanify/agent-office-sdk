import { expect, it } from 'vitest'
import { sheetWith } from '../server/changed-in-office.ts'
import { saved, toCell, until } from './hands.ts'
import { Site } from './site.ts'

it('S08 keeps both frozen headers under the pointer while scrolling past hidden lines and reopening [cap:SH-05]', async () => {
  const site = await Site.open({
    announced: {
      announced: {
        'edit spreadsheet setSheetView': '2026-12-20',
        'edit spreadsheet setHidden': '2026-12-20',
        'edit spreadsheet setCells': '2026-12-20',
      },
      able: {},
    },
  })
  try {
    const { boss, shared } = await site.found()
    const id = await sheetWith(
      boss,
      'Headers',
      [
        ['Code', 'Period'],
        ['Total', 30],
      ],
      shared,
    )
    const { page } = await site.as(boss, '/files/' + id, { width: 1500, height: 920 })
    const grid = page.locator('.ao-grid-scroll')
    const address = () => page.getByLabel('Go to a cell or a name').inputValue()
    await page.getByRole('grid').waitFor()
    await saved(page)
    await toCell(page, 'C3')
    await page.getByRole('button', { name: 'View', exact: true }).click()
    await page.getByRole('menuitem', { name: 'Freeze above and left of this cell' }).click()
    await saved(page)
    await boss.edit(id, [
      { edit: 'setHidden', rows: 'Sheet1!3:4', hidden: true },
      { edit: 'setHidden', columns: 'Sheet1!C:D', hidden: true },
    ])
    const inspect = async () => {
      await page.getByRole('grid').waitFor()
      await saved(page)
      await toCell(page, 'AZ150')
      await until(() => grid.evaluate((el) => el.scrollLeft > 1000 && el.scrollTop > 1000), true)
      await grid.click({ position: { x: 116, y: 51 } })
      await until(address, 'B2')
      await grid.evaluate((el) => el.scrollTo(0, 0))
      await until(() => grid.evaluate((el) => el.scrollLeft === 0 && el.scrollTop === 0), true)
      await grid.click({ position: { x: 179, y: 71 } })
      await until(address, 'E5')
    }
    await inspect()
    await page.reload()
    await inspect()
    expect(await address()).toBe('E5')
  } finally {
    await site.close()
  }
}, 120000)
