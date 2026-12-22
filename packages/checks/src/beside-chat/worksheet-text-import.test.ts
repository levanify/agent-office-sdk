import { expect, it } from 'vitest'
import { cellsOf } from './hands.ts'
import { Site } from './site.ts'

it('U10 T14 imports text using a chosen delimiter, encoding and decimal mark through the workbook editor [cap:SH-76]', async () => {
  const site = await Site.open()
  try {
    const { boss, shared } = await site.found()
    const { page, context } = await site.as(boss, '/files/' + shared, { width: 1360, height: 880 })
    const open = async () => {
      await page.getByRole('button', { name: 'New', exact: true }).click()
      await page.getByRole('menuitem', { name: 'Upload files', exact: true }).waitFor()
      const item = page.getByRole('menuitem', { name: 'Import worksheet text', exact: true })
      expect(await item.count()).toBe(1)
      await item.click()
      const dialog = page.getByRole('dialog', { name: 'Import worksheet text' })
      await dialog.waitFor()
      return dialog
    }
    const cancel = await open()
    await cancel.getByRole('button', { name: 'Cancel' }).click()
    const dialog = await open()
    await dialog.getByLabel('Separator').selectOption('tsv')
    await dialog.getByLabel('Number format').selectOption('de-DE')
    await dialog.getByLabel('Text encoding').selectOption('utf-16le')
    const [input] = await Promise.all([
      page.waitForEvent('filechooser'),
      dialog.getByRole('button', { name: 'Choose text files' }).click(),
    ])
    await input.setFiles({
      name: 'Receipts.csv',
      mimeType: 'text/csv',
      buffer: Buffer.from('\uFEFF1.234\t007\t"Street, Town, Island"\t"10,25"\t=1+2\t令和', 'utf16le'),
    })
    await page.getByRole('button', { name: 'Receipts', description: 'Rename', exact: true }).waitFor()
    await page.getByRole('grid').waitFor()
    const id = new URL(page.url()).pathname.split('/').at(-1)
    if (id === undefined) throw Error('Expected an opened workbook')
    expect(await cellsOf(boss, id, 'Sheet1!A1:F1')).toEqual([
      [1234, '007', 'Street, Town, Island', 10.25, '=1+2', '令和'],
    ])
    await page.reload()
    await page.getByRole('grid').waitFor()
    expect(await cellsOf(boss, id, 'Sheet1!A1:F1')).toEqual([
      [1234, '007', 'Street, Town, Island', 10.25, '=1+2', '令和'],
    ])
    await context.close()
  } finally {
    await site.close()
  }
}, 120000)
