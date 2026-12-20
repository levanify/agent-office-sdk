import { idIn } from '../server/test-office.ts'
import { expect, it } from 'vitest'
import { toCell } from './hands.ts'
import { Site } from './site.ts'

it('S18 prevents keyboard and name-box selection of cells excluded by the sheet rules', async () => {
  const site = await Site.open()
  try {
    const { boss, shared } = await site.found()
    const id = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Selection', in: shared }))
    const sheet = 'Sheet1', rule = { edit: 'protectSheet', sheet, on: true, editable: 'Sheet1!A1:B2' }
    await boss.edit(id, [{ ...rule, allowed: ['selectUnlockedCells'] }])
    const { page } = await site.as(boss, `/files/${id}`)
    const box = page.getByLabel('Go to a cell or a name')
    await page.getByRole('grid').waitFor()
    await toCell(page, 'B2')
    expect(await box.inputValue()).toBe('B2')
    await page.keyboard.press('ArrowDown')
    expect(await box.inputValue()).toBe('B2')
    await toCell(page, 'A1:Z500')
    expect(await box.inputValue()).toBe('B2')
    await toCell(page, 'F3')
    expect(await box.inputValue()).toBe('B2')
    await toCell(page, 'A1')
    expect(await box.inputValue()).toBe('A1')
    await boss.edit(id, [{ ...rule, allowed: ['selectLockedCells'] }])
    await page.reload()
    await page.getByRole('grid').waitFor()
    await toCell(page, 'C2')
    expect(await box.inputValue()).toBe('C2')
    await toCell(page, 'A1:Z500')
    expect(await box.inputValue()).toBe('C2')
    await page.keyboard.press('ArrowLeft')
    expect(await box.inputValue()).toBe('C2')
    await toCell(page, 'B2')
    expect(await box.inputValue()).toBe('C2')
  } finally { await site.close() }
}, 90_000)
