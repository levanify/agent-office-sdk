import { readFile } from 'node:fs/promises'
import { expect, it } from 'vitest'
import { sheetWith } from '../server/changed-in-office.ts'
import { numberIn } from '../server/test-office.ts'
import { Site } from './site.ts'

it('U10 T14 saves the open sheet as UTF-8 tab-separated values without changing it [cap:SH-76]', async () => {
  const site = await Site.open()
  try {
    const { boss, shared } = await site.found()
    const id = await sheetWith(
      boss,
      'Stores',
      [
        ['Store', 'ID'],
        ['京都', '0007'],
      ],
      shared,
    )
    const before = numberIn(await boss.read(id))
    const { page } = await site.as(boss, '/files/' + id, { width: 1360, height: 880 })
    await page.getByRole('grid').waitFor()
    await page.getByRole('button', { name: 'Download', exact: true }).click()
    await page.getByRole('menuitem', { name: 'This sheet as CSV', exact: true }).waitFor()
    const item = page.getByRole('menuitem', { name: 'This sheet as TSV', exact: true })
    expect(await item.count()).toBe(1)
    const [download] = await Promise.all([page.waitForEvent('download'), item.click()])
    expect(download.suggestedFilename()).toMatch(/\.tsv$/)
    expect(await readFile(await download.path(), 'utf8')).toBe('\uFEFFStore\tID\r\n京都\t0007\r\n')
    expect(numberIn(await boss.read(id))).toBe(before)
  } finally {
    await site.close()
  }
}, 120000)
