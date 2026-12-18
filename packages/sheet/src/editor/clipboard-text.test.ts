import { expect, it } from 'vitest'
import { clipIn, rowsOfText, tableOfCells, textOfRows } from './clipboard-text.ts'

it('S19 reads and writes the text that Excel puts on the clipboard', () => {
  expect(rowsOfText('a\tb\r\n1\t"two\nlines"\r\n\t"say ""hi"""\r\n')).toEqual([['a', 'b'], ['1', 'two\nlines'], ['', 'say "hi"']])
  expect(rowsOfText('one')).toEqual([['one']])
  expect(rowsOfText('a\t\n\tb')).toEqual([['a', ''], ['', 'b']])
  expect(rowsOfText('5" pipe\tx')).toEqual([['5" pipe', 'x']])
  const rows = [['a\tb', 'c"d'], ['e\nf', '']]
  expect(rowsOfText(textOfRows(rows))).toEqual(rows)
})
it('S19 writes a table that keeps the exact number, its format and no page code', () => {
  const html = tableOfCells('k1', [[{ text: '1,235 <b>', css: 'font-weight:700;', value: 1234.56, format: '#,##0 "x"', rows: 1, columns: 2 }, undefined]])
  expect(html).toContain('x:num="1234.56"')
  expect(html).toContain('colspan="2"')
  expect(html).toContain('1,235 &lt;b&gt;')
  expect(clipIn(html)).toBe('k1')
})
