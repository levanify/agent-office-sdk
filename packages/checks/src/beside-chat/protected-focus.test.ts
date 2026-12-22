import { expect, it } from 'vitest'
import { sheetWith } from '../server/changed-in-office.ts'
import { cellsOf, toCell, until } from './hands.ts'
import { Site } from './site.ts'

const open = ['selectUnlockedCells']
const locked = ['selectLockedCells']
const sheet = 'Sheet1'
const protect = { edit: 'protectSheet', sheet, on: true, allowed: open }

it('S18 starts at the first permitted visible cell on load and on tab changes [cap:SH-70]', async () => {
  const site = await Site.open()
  try {
    const { boss, shared } = await site.found()
    const id = await sheetWith(boss, 'Focus', [[5, 8]], shared)
    await boss.edit(id, [
      { edit: 'addSheet', name: 'Details' },
      { edit: 'setHidden', rows: 'Sheet1!2:2', hidden: true },
      { ...protect, editable: ['Sheet1!C2', 'Sheet1!H600000', 'Sheet1!B3'] },
      { ...protect, sheet: 'Details', editable: 'Details!D:D' },
    ])
    const { page } = await site.as(boss, '/files/' + id)
    const address = page.getByLabel('Go to a cell or a name')
    await page.getByRole('grid').waitFor()
    expect(await address.inputValue()).toBe('B3')
    await toCell(page, 'H600000')
    expect(await address.inputValue()).toBe('H600000')
    await page.getByRole('tab', { name: 'Details', exact: true }).click()
    expect(await address.inputValue()).toBe('D1')
    await page.getByRole('tab', { name: sheet, exact: true }).click()
    expect(await address.inputValue()).toBe('H600000')
    await until(async () => new URL(page.url()).searchParams.get('place'), 'Sheet1!H600000')
    await page.reload()
    await page.getByRole('grid').waitFor()
    expect(await address.inputValue()).toBe('H600000')
    await page.goto(site.address + '/files/' + id)
    await page.getByRole('grid').waitFor()
    expect(await address.inputValue()).toBe('B3')
  } finally {
    await site.close()
  }
}, 90000)

it('S18 moves a live selection only when a new rule excludes it [cap:SH-70]', async () => {
  const site = await Site.open()
  try {
    const { boss, shared } = await site.found()
    const id = await sheetWith(boss, 'Changing policy', [[4, 5, 6]], shared)
    await boss.edit(id, [{ ...protect, editable: 'Sheet1!A1:B1' }])
    const { page } = await site.as(boss, '/files/' + id)
    const address = page.getByLabel('Go to a cell or a name')
    await page.getByRole('grid').waitFor()
    await toCell(page, 'B1')
    expect(await address.inputValue()).toBe('B1')
    await boss.edit(id, [{ ...protect, allowed: locked }])
    await until(() => address.inputValue(), 'C1', 10)
    await boss.edit(id, [{ ...protect, allowed: open }])
    await until(() => address.inputValue(), 'A1', 10)
  } finally {
    await site.close()
  }
}, 90000)

it('S18 keeps a pointer drag inside selectable cells and refuses a mixed paste atomically [cap:SH-70]', async () => {
  const site = await Site.open()
  try {
    const { boss, shared } = await site.found()
    const id = await sheetWith(boss, 'Protected input', [[4, 5, 6]], shared)
    await boss.edit(id, [{ ...protect, editable: 'Sheet1!A1:B1' }])
    const { page } = await site.as(boss, '/files/' + id)
    const address = page.getByLabel('Go to a cell or a name')
    const grid = await page.locator('.ao-grid-scroll').boundingBox()
    if (grid === null) throw new Error('The sheet is not visible')
    const y = grid.y + 32
    const drag = async (end: number) => {
      await page.mouse.move(grid.x + 64, y)
      await page.mouse.down()
      await page.mouse.move(grid.x + end, y)
      await page.mouse.up()
    }
    const selected = async () => page.getByRole('gridcell', { selected: true }).allTextContents()
    await drag(128)
    await until(selected, ['4', '5'], 5)
    await drag(192)
    await until(selected, ['4'], 5)
    expect(await address.inputValue()).toBe('A1')
    const paste = async (text: string) => {
      await toCell(page, 'B1')
      await page.evaluate((data) => {
        const clipboardData = new DataTransfer()
        clipboardData.setData('text/plain', data)
        document.activeElement?.dispatchEvent(
          new ClipboardEvent('paste', { clipboardData, bubbles: true, cancelable: true }),
        )
      }, text)
    }
    await paste('11\t12')
    await page
      .getByText(/is locked|sheet is protected/i)
      .filter({ visible: true })
      .first()
      .waitFor({ timeout: 8000 })
    expect(await cellsOf(boss, id, 'Sheet1!A1:C1')).toEqual([[4, 5, 6]])
    await page.keyboard.press('Escape')
    await paste('11')
    await until(() => cellsOf(boss, id, 'Sheet1!A1:C1'), [[4, 11, 6]], 10)
  } finally {
    await site.close()
  }
}, 90000)
