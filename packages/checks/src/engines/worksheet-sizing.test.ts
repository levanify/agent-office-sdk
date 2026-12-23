import { readFile } from 'node:fs/promises'
import { isRefusal, type Refusal } from '@office/core'
import { loadFonts, shelfContext, type FontBook, type FontKey } from '@office/draw'
import { unpackFiles } from '@office/ooxml'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'
import { fontFolder } from '../access/office-with-real-files.ts'

function accepted<T>(v: T | Refusal): T {
  if (isRefusal(v)) throw new Error(v.message)
  return v
}
const loaded = () => loadFonts((file) => readFile(new URL(file, fontFolder)))
const newBook = () => workbooks.create('Sizing', { context: shelfContext })
type Book = ReturnType<typeof newBook>
const first = 'Sheet1!A1',
  columns = 'Sheet1!A:A'
const regular = { family: 'Calibri', bold: false, italic: false }
const xml = (book: Book) =>
  new TextDecoder().decode(unpackFiles(accepted(book.exportOffice()).bytes).get('xl/worksheets/sheet1.xml'))
const pixels = (book: Book) => Math.round(Number(/<col\b[^>]*\bwidth="([^"]+)"/.exec(xml(book))?.[1]) * 7)
const advance = (fonts: FontBook, text: string, font: FontKey, size: number) => (fonts.width(text, font) * size * 4) / 3
const fit = (book: Book) => accepted(book.edit([{ edit: 'setSize', columns, size: 'fit' }]))

it('S08 fits mixed font runs to actual glyph widths and restores manual sizing after undo [cap:SH-03]', async () => {
  const fonts = await loaded(),
    book = newBook()
  accepted(
    book.edit([
      { edit: 'setCells', at: first, values: [['MWMW Net']] },
      { edit: 'setTextStyle', at: first, from: 0, to: 4, font: { name: 'Arial', size: 28, bold: true } },
      { edit: 'setSize', columns, size: 90 },
      { edit: 'setSize', rows: 'Sheet1!1:1', size: 45 },
    ]),
  )
  const expected =
    Math.ceil(
      advance(fonts, 'MWMW', { family: 'Arial', bold: true, italic: false }, 28) + advance(fonts, ' Net', regular, 11),
    ) + 5
  expect(pixels(book)).toBe(120)
  fit(book)
  expect(pixels(book)).toBe(expected)
  accepted(book.undo())
  expect(pixels(book)).toBe(120)
  accepted(book.redo())
  const copy = accepted(
    workbooks.importOffice(accepted(book.exportOffice()).bytes, 'Sizing.xlsx', { context: shelfContext }),
  )
  expect(pixels(copy)).toBe(expected)
  expect(xml(copy)).toContain('ht="45"')
  fit(copy)
  expect(pixels(copy)).toBe(expected)
  copy.dispose()
  book.dispose()
})

it('S08 excludes hidden rows and merged titles when fitting visible wrapped lines [cap:SH-03]', async () => {
  const fonts = await loaded(),
    book = newBook()
  accepted(
    book.edit([
      {
        edit: 'setCells',
        at: first,
        values: [['West\nNorth'], ['Very long hidden explanation'], ['A title spanning both columns']],
      },
      { edit: 'setHidden', rows: 'Sheet1!2:2', hidden: true },
      { edit: 'mergeCells', range: 'Sheet1!A3:B3', how: 'merge' },
      { edit: 'setStyle', range: first, alignment: { wrap: true } },
    ]),
  )
  fit(book)
  expect(pixels(book)).toBe(
    Math.ceil(Math.max(advance(fonts, 'West', regular, 11), advance(fonts, 'North', regular, 11))) + 5,
  )
  expect(xml(book)).toContain('hidden="1"')
  expect(xml(book)).toContain('ref="A3:B3"')
  accepted(book.edit([{ edit: 'setHidden', rows: 'Sheet1!2:2', hidden: false }]))
  fit(book)
  expect(pixels(book)).toBe(Math.ceil(advance(fonts, 'Very long hidden explanation', regular, 11)) + 5)
  book.dispose()
})

it('S08 fits vertical labels to the face height and stacked labels to the widest glyph [cap:SH-03]', async () => {
  const fonts = await loaded(),
    book = newBook()
  const { ascent, descent } = fonts.face(regular).metrics
  accepted(
    book.edit([
      { edit: 'setCells', at: first, values: [['WiWiWi']] },
      { edit: 'setStyle', range: first, font: { size: 24 }, alignment: { turn: 90 } },
    ]),
  )
  fit(book)
  expect(pixels(book)).toBe(Math.round(ascent * 32) + Math.round(descent * 32) + 2 + 5)
  accepted(book.edit([{ edit: 'setStyle', range: first, alignment: { turn: 255 } }]))
  fit(book)
  expect(pixels(book)).toBe(Math.ceil(advance(fonts, 'W', regular, 24)) + 5)
  book.dispose()
})
