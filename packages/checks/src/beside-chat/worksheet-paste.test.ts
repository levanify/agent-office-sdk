import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { sheetWith } from '../server/changed-in-office.ts'
import { saved, until } from './hands.ts'
import { Site } from './site.ts'

it('S19 pastes clipboard values, formulas and styles independently through the worksheet dialog [cap:SH-07]', async () => {
  const site = await Site.open({
    announced: {
      announced: {
        'edit spreadsheet copyCells': '2026-12-20',
        'edit spreadsheet setStyle': '2026-12-20',
        'edit spreadsheet setCells': '2026-12-20',
      },
      able: {},
    },
  })
  try {
    const { boss, shared } = await site.found()
    const id = await sheetWith(
      boss,
      'Margins',
      [
        [2, '=A1*3'],
        [5, 9],
      ],
      shared,
    )
    await boss.edit(id, [
      { edit: 'setStyle', range: 'Sheet1!B1', numberFormat: '0.00' },
      { edit: 'setStyle', range: 'Sheet1!B2', numberFormat: '0.0' },
    ])
    const { page } = await site.as(boss, '/files/' + id, { width: 1500, height: 920 })
    const grid = page.locator('.ao-grid-scroll')
    const cell = Schema.Struct({ value: Schema.Finite, shown: Schema.String, formula: Schema.optional(Schema.String) })
    const read = async () =>
      Schema.decodeUnknownSync(Schema.Array(Schema.Array(cell)))(
        (await boss.read(id, { place: 'Sheet1!B2' }))['cells'],
      )[0]?.[0]
    await page.getByRole('grid').waitFor()
    await saved(page)
    const paste = async (what: string) => {
      await grid.click({ button: 'right', position: { x: 122, y: 30 } })
      await page.getByRole('menuitem', { name: 'Copy', exact: true }).click()
      await until(() => page.evaluate(async () => (await navigator.clipboard.readText()).trim() === '6.00'), true)
      await grid.click({ button: 'right', position: { x: 122, y: 50 } })
      await page.getByRole('menuitem', { name: 'Paste in another way' }).click()
      const dialog = page.getByRole('dialog', { name: 'Paste' })
      await dialog.getByLabel('What to paste').selectOption(what)
      await dialog.getByRole('button', { name: 'Paste', exact: true }).click()
    }
    await paste('values')
    await until(read, { value: 6, shown: '6.0' })
    await saved(page)
    await paste('formulas')
    await until(read, { value: 15, shown: '15.0', formula: '=A2*3' })
    await saved(page)
    await paste('formats')
    await until(read, { value: 15, shown: '15.00', formula: '=A2*3' })
    await saved(page)
    await page.reload()
    await page.getByRole('grid').waitFor()
    await saved(page)
    expect(await read()).toEqual({ value: 15, shown: '15.00', formula: '=A2*3' })
  } finally {
    await site.close()
  }
}, 120000)
