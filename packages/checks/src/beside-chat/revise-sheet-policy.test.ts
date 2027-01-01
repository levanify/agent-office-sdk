import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { sheetWith } from '../server/changed-in-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('S18 inspects and revises protected worksheet actions without removing the protection [cap:SH-70]', async () => {
  const site = await Site.open({
    announced: {
      announced: { 'edit spreadsheet protectSheet': '2026-12-21', 'edit spreadsheet setCells': '2026-12-21' },
      able: {},
    },
  })
  try {
    const { boss, shared } = await site.found()
    const id = await sheetWith(boss, 'Controlled', [[4, 5, 6]], shared)
    await boss.edit(id, [
      {
        edit: 'protectSheet',
        sheet: 'Sheet1',
        on: true,
        editable: 'Sheet1!A1',
        allowed: ['selectUnlockedCells', 'sort'],
      },
    ])
    const { page } = await site.as(boss, '/files/' + id)
    const open = async () => {
      await page.getByRole('grid').waitFor()
      await page.getByRole('button', { name: 'Data', exact: true }).click()
      await page.getByRole('menuitem', { name: 'Protect this sheet' }).click()
      await page.getByRole('button', { name: 'Take it off' }).waitFor()
    }
    const inspect = Schema.Struct({
      objects: Schema.Array(
        Schema.Struct({
          cell: Schema.Struct({
            protection: Schema.Struct({ allowed: Schema.Array(Schema.String), locked: Schema.Boolean }),
          }),
        }),
      ),
    })
    const current = async () =>
      Schema.decodeUnknownSync(inspect)(await boss.read(id, { what: 'object', place: 'Sheet1!A1:C1' })).objects.map(
        (item) => item.cell.protection,
      )
    await open()
    const sort = page.getByRole('checkbox', { name: 'Sort', exact: true })
    expect(await sort.count()).toBe(1)
    expect(await sort.isChecked()).toBe(true)
    expect(await page.getByRole('checkbox', { name: 'Choose locked cells' }).isChecked()).toBe(false)
    await sort.uncheck()
    await page.getByRole('checkbox', { name: 'Format cells' }).check()
    await page.getByLabel('Additional cells to unlock').fill('B1')
    await page.getByRole('button', { name: 'Save rules' }).click()
    await until(
      current,
      [false, false, true].map((locked) => ({ locked, allowed: ['selectUnlockedCells', 'formatCells'] })),
    )
    await page.reload()
    await open()
    expect(await sort.isChecked()).toBe(false)
    expect(await page.getByRole('checkbox', { name: 'Format cells' }).isChecked()).toBe(true)
    await page.getByRole('button', { name: 'Take it off' }).click()
    await until(
      async () => JSON.stringify(await boss.read(id, { what: 'object', place: 'Sheet1!B1' })).includes('"protection"'),
      false,
    )
  } finally {
    await site.close()
  }
}, 90_000)
