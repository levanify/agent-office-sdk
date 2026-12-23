import { expect, it } from 'vitest'
import { madeFile, opened, partIn, put, written } from './made-file.ts'

it('N05 leaves an ordinary formula of an uploaded file without a mark after another cell changes [cap:SH-73]', () => {
  const formulas = ['SUM(ROW(B1:B6))', 'SUM(TRANSPOSE(B1:B6))', 'SUMPRODUCT(IF(A1:A6="x",B1:B6,0))'],
    rows = formulas
      .map((text, i) => `<row r="${i + 1}"><c r="D${i + 1}"><f>${text.replaceAll('"', '&quot;')}</f><v>1</v></c></row>`)
      .join(''),
    book = opened(madeFile({ sheets: [{ rows }] }))
  put(book, 'F1', { typed: 7 })
  const sheet = partIn(written(book).bytes, 'xl/worksheets/sheet1.xml')
  expect(sheet).toContain('<v>7</v>')
  expect([...sheet.matchAll(/<f\b([^>]*)>/g)].map(([, about]) => about)).toEqual(['', '', ''])
})
