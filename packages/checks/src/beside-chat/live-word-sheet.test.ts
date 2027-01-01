import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { agentOf, idIn, numberIn } from '../server/test-office.ts'
import { cellsOf, toCell, until } from './hands.ts'
import { Site } from './site.ts'
it('W01 L01 previews a Word live sheet, rejects a stale range and returns to the same table after recalculation and independent undo [cap:DO-42]', async () => {
  const site = await Site.open()
  try {
    const { boss, shared } = await site.found()
    const model = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Fleet budget', in: shared }))
    const begin = await boss.edit(model, [
      {
        edit: 'setCells',
        at: 'Sheet1!D4',
        values: [
          ['Input', 12],
          ['Double', '=E4*2'],
        ],
      },
    ])
    const initial = await boss.do('create', { type: 'document', title: 'Freight', in: shared })
    const id = idIn(initial),
      agent = await agentOf(boss)
    const revision = async () => numberIn(await agent.read(id))
    const saved = async () =>
      Schema.decodeUnknownSync(Schema.Struct({ objects: Schema.Array(Schema.Struct({ text: Schema.String })) }))(
        await agent.read(id, { what: 'object', place: 'table 1 B2' }),
      ).objects[0]?.text
    const { page } = await site.as(boss, '/files/' + id, { width: 1600, height: 980 })
    const wait = { timeout: 10000 }
    const choose = async () => {
      await page.getByRole('button', { name: 'Insert', exact: true }).click(wait)
      await page.getByRole('menuitem', { name: 'Table', exact: true }).click(wait)
      const dialog = page.getByRole('dialog', { name: 'Add a table' })
      await dialog.getByLabel('Rows', { exact: true }).waitFor(wait)
      const cells = dialog.getByLabel('Live sheet range', { exact: true })
      expect(await cells.count()).toBe(1)
      await dialog.getByLabel('Find a spreadsheet').fill('Fleet budget', wait)
      await dialog.getByRole('button', { name: 'Find', exact: true }).click(wait)
      await dialog
        .getByRole('combobox', { name: 'Spreadsheet', exact: true })
        .selectOption({ label: 'Fleet budget' }, wait)
      const preview = dialog.getByRole('button', { name: 'Preview live sheet', exact: true })
      const insert = dialog.getByRole('button', { name: 'Insert live sheet', exact: true })
      const sample = dialog.getByRole('table', { name: 'Live sheet preview' })
      const review = async (ver: number, value: string) => {
        await cells.fill('Sheet1!D4:E5', wait)
        await preview.click(wait)
        await sample.waitFor(wait)
        expect(await sample.innerText()).toContain(value)
        expect(await dialog.innerText()).toContain('Revision ' + ver)
        expect(await insert.isEnabled()).toBe(true)
      }
      return { cells, preview, insert, sample, review }
    }
    const first = await choose()
    await first.cells.fill('Sheet1!A1:BL1', wait)
    expect(await first.preview.isDisabled()).toBe(true)
    await first.review(numberIn(begin), '24')
    await first.cells.fill('Sheet1!D4:D5', wait)
    expect(await first.sample.count()).toBe(0)
    expect(await first.insert.isDisabled()).toBe(true)
    await first.review(numberIn(begin), '24')
    const later = await boss.edit(model, [{ edit: 'setCells', at: 'Sheet1!E4', values: [[17]] }])
    await first.insert.click(wait)
    await page
      .getByText(/spreadsheet revision changed/i)
      .first()
      .waitFor(wait)
    expect(await revision()).toBe(numberIn(initial))
    const second = await choose()
    await second.review(numberIn(later), '34')
    await second.insert.click(wait)
    const enter = page.getByRole('button', { name: 'Edit live sheet', exact: true })
    await enter.click(wait)
    const frame = page.getByRole('region', { name: 'Live spreadsheet' })
    await frame.getByRole('grid').waitFor(wait)
    expect(await frame.getByLabel('Go to a cell or a name').inputValue()).toMatch(/^D4/)
    await toCell(page, 'E4')
    await page.keyboard.type('26')
    await page.keyboard.press('Enter')
    const latest = () => cellsOf(boss, model, 'Sheet1!E4:E5')
    await until(latest, [[26], [52]], 10)
    expect(await saved()).toBe('34')
    await frame.getByRole('button', { name: 'Update document table', exact: true }).click(wait)
    await until(saved, '52', 12)
    await frame.getByRole('button', { name: /^Undo \(/ }).click(wait)
    await until(latest, [[17], [34]], 10)
    expect(await saved()).toBe('52')
    await frame.getByRole('button', { name: 'Return to document', exact: true }).click(wait)
    await until(
      () => page.getByRole('textbox', { name: 'Document', exact: true }).and(page.locator(':focus')).count(),
      1,
      8,
    )
    expect(await enter.count()).toBe(1)
    await page.getByRole('button', { name: /^Undo \(/ }).click(wait)
    await until(saved, '34', 12)
    expect(await latest()).toEqual([[17], [34]])
  } finally {
    await site.close()
  }
}, 180000)
