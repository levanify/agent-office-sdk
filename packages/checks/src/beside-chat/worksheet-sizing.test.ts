import { expect, it } from 'vitest'
import { sheetWith } from '../server/changed-in-office.ts'
import { saved } from './hands.ts'
import { Site } from './site.ts'

it('S08 reflows wrapped text as an editor fits, undoes and reopens manual and automatic sizes [cap:SH-03]', async () => {
  const site = await Site.open({
    announced: {
      announced: {
        'edit spreadsheet setSize': '2026-12-20',
        'edit spreadsheet setCells': '2026-12-20',
        'edit spreadsheet setStyle': '2026-12-20',
      },
      able: {},
    },
  })
  try {
    const { boss, shared } = await site.found()
    const id = await sheetWith(boss, 'Print sizes', [['West region annual forecast']], shared)
    await boss.edit(id, [
      { edit: 'setStyle', range: 'Sheet1!A1', alignment: { wrap: true } },
      { edit: 'setSize', rows: 'Sheet1!1:1', size: 24 },
    ])
    const { page } = await site.as(boss, '/files/' + id)
    const dialog = page.getByRole('dialog', { name: 'Size' })
    const points = dialog.getByLabel('Points')
    const show = async (axis: 'row' | 'column') => {
      await page.getByRole('grid').waitFor()
      await saved(page)
      await page
        .locator('.ao-grid-scroll')
        .click({ button: 'right', position: axis === 'row' ? { x: 15, y: 29 } : { x: 52, y: 10 } })
      await page.getByRole('menuitem', { name: 'Set the size', exact: true }).click()
      await points.waitFor()
    }
    const size = async (axis: 'row' | 'column') => {
      await show(axis)
      const value = Number(await points.inputValue())
      await dialog.getByRole('button', { name: 'Cancel' }).click()
      return value
    }
    const fit = async (axis: 'row' | 'column') => {
      await show(axis)
      await dialog.getByRole('button', { name: 'Fit to what is inside' }).click()
      await saved(page)
    }
    await show('column')
    await points.fill('39')
    await dialog.getByRole('button', { name: 'Set', exact: true }).click()
    expect(await size('column')).toBe(39)
    expect(await size('row')).toBe(24)
    await fit('row')
    const tall = await size('row')
    expect(tall).toBeGreaterThan(45)
    await fit('column')
    const wide = await size('column')
    expect(wide).toBeGreaterThan(100)
    expect(await size('row')).toBeLessThan(tall)
    await page.keyboard.press('ControlOrMeta+z')
    expect(await size('column')).toBe(39)
    expect(await size('row')).toBe(tall)
    await page.reload()
    expect(await size('column')).toBe(39)
    expect(await size('row')).toBe(tall)
    await fit('column')
    await page.reload()
    expect(await size('column')).toBe(wide)
    expect(await size('row')).toBeLessThan(tall)
  } finally {
    await site.close()
  }
}, 120000)
