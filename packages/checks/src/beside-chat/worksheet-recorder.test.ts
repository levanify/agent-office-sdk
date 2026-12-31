import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { sheetWith } from '../server/changed-in-office.ts'
import { saved, until } from './hands.ts'
import { Site } from './site.ts'

it('S07 records ordinary toolbar changes, inspects the translated cells and reverses a replay once [cap:SH-82] [cap:CMD-SPREADSHEET-RECORD-OPERATIONS]', async () => {
  const site = await Site.open({
    announced: {
      announced: {
        'edit spreadsheet recordOperations': '2026-12-20',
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
        [0.05, 3400],
        [0.25, 1234],
      ],
      shared,
    )
    const { page } = await site.as(boss, '/files/' + id, { width: 1550, height: 920 })
    const grid = page.locator('.ao-grid-scroll')
    const read = async () =>
      Schema.decodeUnknownSync(
        Schema.Array(Schema.Array(Schema.Struct({ value: Schema.Finite, shown: Schema.optional(Schema.String) }))),
      )((await boss.read(id, { place: 'Sheet1!A2:B2' }))['cells'])[0]?.map((c) => c.shown ?? String(c.value))
    await page.getByRole('grid').waitFor()
    await saved(page)
    await grid.click({ position: { x: 55, y: 30 } })
    await page.getByRole('button', { name: /^Format cells/ }).click()
    await page.getByRole('button', { name: 'Record formatting' }).click()
    await page.getByRole('button', { name: /^Percent \(/ }).click()
    await saved(page)
    await grid.click({ position: { x: 122, y: 30 } })
    await page.getByRole('button', { name: /^Thousands \(/ }).click()
    await saved(page)
    await page.getByRole('button', { name: 'Stop recording' }).click()
    const field = page.getByLabel('Formatting steps')
    const sequence = await field.inputValue()
    expect(Schema.decodeUnknownSync(Schema.Unknown)(JSON.parse(sequence))).toEqual([
      { edit: 'setStyle', range: 'A1', numberFormat: '0%' },
      { edit: 'setStyle', range: 'B1', numberFormat: '#,##0.00' },
    ])
    await grid.click({ position: { x: 55, y: 50 } })
    const preview = page.getByRole('list', { name: 'Formats to replay' })
    expect(await preview.locator('strong').allTextContents()).toEqual(['Sheet1!A2', 'Sheet1!B2'])
    const before = ['0.25', '1234']
    expect(await read()).toEqual(before)
    const replay = page.getByRole('button', { name: 'Replay formatting' })
    await field.fill('[{"edit":"setStyle","range":"A1","locked":false}]')
    expect(await replay.count()).toBe(0)
    await field.fill(sequence)
    await replay.click()
    const after = ['25%', '1,234.00']
    await until(read, after)
    await saved(page)
    await page.getByRole('button', { name: /^Undo \(/ }).click()
    await until(read, before)
    await saved(page)
    await page.getByRole('button', { name: /^Redo \(/ }).click()
    await until(read, after)
    await saved(page)
    await page.getByRole('button', { name: 'Discard recording' }).click()
    expect(await field.inputValue()).toBe('')
    expect(await replay.count()).toBe(0)
    await page.reload()
    await page.getByRole('grid').waitFor()
    await saved(page)
    expect(await read()).toEqual(after)
  } finally {
    await site.close()
  }
}, 120000)
