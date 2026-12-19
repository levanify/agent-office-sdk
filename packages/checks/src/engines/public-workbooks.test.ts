import { existsSync } from 'node:fs'
import { basename } from 'node:path'
import { fileURLToPath } from 'node:url'
import { describe, expect, it } from 'vitest'
import { explained, notOpened } from './public-workbooks.data.ts'
import { comparedWithExcel, sources, unexplained, workbooksIn, type Source } from './public-workbooks.ts'

const here = fileURLToPath(new URL('../../../../reference/', import.meta.url)), used: readonly (readonly [Source, number, number])[] = [['Apache POI', 300, 29_000], ['Open XML SDK', 100, 7_000]]
describe.skipIf(!existsSync(here))('public workbooks that nobody looked at while building', () => {
  it.each(used)('N22 comes to the numbers that Excel saved in the workbooks of %s, or says that it did not work them out', async (source, least, cells) => {
    const wrong: string[] = []
    let opened = 0, same = 0
    for (const path of await workbooksIn(`${here}${sources[source]}`)) {
      const book = await comparedWithExcel(path)
      if (book === 'not opened') { if (!notOpened.has(basename(path))) wrong.push(`${path} cannot be opened`); continue }
      if (book === 'not by Excel') continue
      opened++
      same += book.cells.filter((c) => c.is === 'same').length
      wrong.push(...unexplained(book, explained))
    }
    expect(wrong).toEqual([])
    expect(opened).toBeGreaterThanOrEqual(least)
    expect(same).toBeGreaterThanOrEqual(cells)
  }, 900_000)
})
