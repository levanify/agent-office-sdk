import { expect, it } from 'vitest'
import { worked } from '../calculator/worked-workbook.ts'
import { contentOf } from './content.ts'

it('T18 ends a page of cells at a size and goes on with the next row', () => {
  const { book } = worked(Object.fromEntries(Array.from({ length: 40 }, (_, i) => [`B${i + 1}`, 'x'.repeat(100)]))),
    pages: string[] = []
  let after: string | undefined
  do {
    const page = contentOf(book, { place: 'S!A1:Z40', after, limit: 500, mostLetters: 1_500 })
    if ('refused' in page) throw new Error(page.message)
    pages.push(page.range)
    expect(page.cells.every((row) => row.length === 26)).toBe(true)
    after = page.next
  } while (after !== undefined)
  expect(pages).toEqual(['S!A1:Z11', 'S!A12:Z22', 'S!A23:Z33', 'S!A34:Z40'])
  expect(contentOf(book, { place: 'S!B1:B3', after: undefined, limit: 500, mostLetters: 10 })).toMatchObject({
    range: 'S!B1',
    next: '1',
  })
})
