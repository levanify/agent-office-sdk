import { readFile } from 'node:fs/promises'
import { expect, it } from 'vitest'
import { sheetWith } from '../server/changed-in-office.ts'
import { numberIn } from '../server/test-office.ts'
import { Site } from './site.ts'

it('U10 T14 downloads the selected worksheet with explicit separators, decimal marks and encoding [cap:SH-76]', async () => {
  const site = await Site.open()
  try {
    const { boss, shared } = await site.found()
    const id = await sheetWith(boss, 'Amounts', [[1.25, '0012', '=A1*2', 'Schöne Grüße']], shared)
    const before = numberIn(await boss.read(id))
    const { page, context } = await site.as(boss, '/files/' + id, { width: 1360, height: 880 })
    await page.getByRole('grid').waitFor()
    const open = async () => {
      await page.getByRole('button', { name: 'Download', exact: true }).click()
      await page.getByRole('menuitem', { name: 'This sheet as TSV', exact: true }).waitFor()
      const item = page.getByRole('menuitem', { name: 'Text file settings', exact: true })
      expect(await item.count()).toBe(1)
      await item.click()
      const dialog = page.getByRole('dialog', { name: 'Download worksheet values' })
      await dialog.waitFor()
      return dialog
    }
    const cancel = await open()
    await cancel.getByRole('button', { name: 'Cancel' }).click()
    expect(numberIn(await boss.read(id))).toBe(before)
    for (const format of ['csv', 'tsv'] as const) {
      const dialog = await open()
      await dialog.getByLabel('Separator').selectOption(format)
      await dialog.getByLabel('Number format').selectOption('de-DE')
      await dialog.getByLabel('Text encoding').selectOption('utf-16le')
      const [download] = await Promise.all([
        page.waitForEvent('download'),
        dialog.getByRole('button', { name: 'Download values' }).click(),
      ])
      expect(download.suggestedFilename().endsWith('.' + format)).toBe(true)
      expect(await readFile(await download.path(), 'utf16le')).toBe(
        '\uFEFF' + ['"1,25"', '0012', '"2,5"', 'Schöne Grüße'].join(format === 'csv' ? ',' : '\t') + '\r\n',
      )
      expect(numberIn(await boss.read(id))).toBe(before)
    }
    await context.close()
  } finally {
    await site.close()
  }
}, 120000)
