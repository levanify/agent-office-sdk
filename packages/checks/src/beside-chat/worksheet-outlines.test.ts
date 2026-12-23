import { OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { given, sheetWith } from '../server/changed-in-office.ts'
import { saved, until } from './hands.ts'
import { Site } from './site.ts'

it('S08 reopens the outer and inner worksheet outlines separately after reloading the grid [cap:SH-06]', async () => {
  const site = await Site.open({
    announced: {
      announced: {
        'edit spreadsheet setGroup': '2026-12-20',
        'edit spreadsheet setHidden': '2026-12-20',
        'edit spreadsheet setCells': '2026-12-20',
      },
      able: {},
    },
  })
  try {
    const { boss, shared } = await site.found()
    const id = await sheetWith(boss, 'Details', [['Amount'], [10], [20], [30], [40], [50], ['Total']], shared)
    await boss.edit(id, [
      { edit: 'setGroup', rows: 'Sheet1!2:6', level: 1 },
      { edit: 'setHidden', rows: 'Sheet1!2:2', hidden: true },
      { edit: 'setGroup', rows: 'Sheet1!3:4', level: 2, closed: true },
    ])
    const { page } = await site.as(boss, '/files/' + id, { width: 1500, height: 920 })
    const grid = page.locator('.ao-grid-scroll')
    const hidden = async () => {
      const xml = OfficePackage.open(await given(boss, id)).text('xl/worksheets/sheet1.xml') ?? ''
      return Array.from(xml.matchAll(/<row\b(?=[^>]*hidden="1")[^>]*\br="(\d+)"/g), (m) => Number(m[1]))
    }
    await page.getByRole('grid').waitFor()
    await saved(page)
    expect(await hidden()).toEqual([2, 3, 4])
    await grid.click({ position: { x: 7, y: 90 } })
    await until(hidden, [2, 3, 4, 5, 6])
    await saved(page)
    await page.reload()
    await page.getByRole('grid').waitFor()
    await saved(page)
    await grid.click({ position: { x: 7, y: 50 } })
    await until(hidden, [2, 3, 4])
    await saved(page)
    await grid.click({ position: { x: 21, y: 50 } })
    await until(hidden, [2])
    await saved(page)
  } finally {
    await site.close()
  }
}, 120000)
