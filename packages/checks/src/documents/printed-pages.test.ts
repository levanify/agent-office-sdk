import { isRefusal } from '@office/core'
import { documentPages, pages, readDocument, type Doc } from '@office/doc'
import { picturePainter } from '@office/server'
import { beforeAll, describe, expect, it } from 'vitest'
import { pagesIn } from '../engines/read-pages.ts'
import { documentWith } from './tracked-document.ts'

const fontFolder = new URL('../../../draw/fonts/', import.meta.url)
const line = 'Orders rose again while the cost of freight fell, so the margin widened across most of the regions. '
const paragraph = (text: string, look = ''): string =>
  `<w:p><w:pPr>${look}</w:pPr><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`
const report = (): Doc =>
  readDocument(
    documentWith(
      ['Alpha', 'Bravo', 'Charlie', 'Delta', 'Echo']
        .map((name, i) =>
          paragraph(`${name} ${line.repeat(3 + i)}${name}`, i === 0 ? '' : '<w:pageBreakBefore/><w:jc w:val="both"/>'),
        )
        .join(''),
    ),
    'Report',
  ).doc

describe('a selection of document pages', () => {
  let painter: Awaited<ReturnType<typeof picturePainter>>
  beforeAll(async () => {
    painter = await picturePainter(fontFolder)
  }, 60_000)
  const printed = async (place: string | undefined) => {
    const doc = report(),
      chosen = pages(doc, place, documentPages(doc, painter.fonts))
    if (isRefusal(chosen)) return chosen
    const made = await painter.pdf(chosen, 'Report')
    if (isRefusal(made)) throw Error(made.message)
    return pagesIn(made.bytes).map((page) => page.words)
  }
  it('T14 W04 prints chosen pages in the order asked with every line where the whole document has it [cap:DO-72]', async () => {
    const whole = await printed(undefined),
      some = await printed('pages 4, 2-3')
    if (isRefusal(whole) || isRefusal(some)) throw Error('Nothing was printed')
    expect(whole).toHaveLength(5)
    expect(some.map((words) => words[0]?.text)).toEqual(['Delta', 'Bravo', 'Charlie'])
    expect(some).toEqual([whole[3], whole[1], whole[2]])
    for (const words of some) {
      expect(new Set(words.map((w) => w.y)).size).toBeGreaterThan(3)
      expect(
        words.every((w) => w.x > 0 && w.y > 0 && w.right < (11906 / 1440) * 150 && w.bottom < (16838 / 1440) * 150),
      ).toBe(true)
    }
  }, 60_000)
  it('T14 refuses a selection past the end, out of order, repeated or empty instead of printing something else [cap:DO-72]', async () => {
    for (const place of ['pages 2-9', 'pages 0-2', 'pages 3-2', 'pages 2, 1-3', 'pages 6']) {
      const refused = await printed(place)
      expect([place, isRefusal(refused) ? refused.refused : 'printed']).toEqual([place, 'invalid'])
      expect(isRefusal(refused) ? refused.message : '').toMatch(/1 through 5/)
    }
  }, 60_000)
})
