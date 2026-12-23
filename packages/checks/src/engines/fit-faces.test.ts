import { readFile } from 'node:fs/promises'
import { isRefusal, type Refusal } from '@office/core'
import { loadFonts, shelfContext } from '@office/draw'
import { unpackFiles } from '@office/ooxml'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'
import { fontFolder } from '../access/office-with-real-files.ts'
import { fitFonts } from './fit-metrics.ts'

function accepted<T>(v: T | Refusal): T {
  if (isRefusal(v)) throw new Error(v.message)
  return v
}
const newBook = () => workbooks.create('Input', { context: shelfContext })
const pixels = (book: ReturnType<typeof newBook>) => {
  const xml = new TextDecoder().decode(unpackFiles(accepted(book.exportOffice()).bytes).get('xl/worksheets/sheet1.xml'))
  return Math.round(Number(/<col\b[^>]*\bwidth="([^"]+)"/.exec(xml)?.[1]) * 7)
}

it('S08 measures every bundled family and weight using actual advances across repeated fits [cap:SH-03]', async () => {
  const fonts = await loadFonts((file) => readFile(new URL(file, fontFolder))),
    book = newBook(),
    label = 'Q4 €15.50 – Zürich / Mw!'
  accepted(book.edit([{ edit: 'setCells', at: 'Sheet1!A1', values: [[label]] }]))
  for (const font of fitFonts()) {
    const { family: name, bold, italic } = font
    accepted(
      book.edit([
        { edit: 'setStyle', range: 'Sheet1!A1', font: { name, bold, italic, size: 15 } },
        { edit: 'setSize', columns: 'Sheet1!A:A', size: 'fit' },
      ]),
    )
    expect(pixels(book), JSON.stringify(font)).toBe(Math.ceil(fonts.width(label, font) * 20) + 5)
  }
  book.dispose()
})

it('S08 fits displayed numbers with indentation, caps very wide labels and refuses excessive explicit sizes [cap:SH-03]', async () => {
  const fonts = await loadFonts((file) => readFile(new URL(file, fontFolder))),
    book = newBook(),
    font = { family: 'Calibri', bold: false, italic: false }
  const columns = 'Sheet1!A:A',
    at = 'Sheet1!A1',
    label = '1,234,567.50',
    em = (11 * 4) / 3
  accepted(
    book.edit([
      { edit: 'setCells', at, values: [[1234567.5]] },
      { edit: 'setStyle', range: at, numberFormat: '#,##0.00', alignment: { indent: 2, across: 'right' } },
      { edit: 'setSize', columns, size: 'fit' },
    ]),
  )
  const snapped = Array.from(label, (letter) => Math.round(fonts.width(letter, font) * em)).reduce((a, b) => a + b, 0)
  expect(pixels(book)).toBe(
    Math.max(Math.ceil(fonts.width(label, font) * em), snapped) +
      Math.round(fonts.width(' ', font) * Math.round(em)) * 6 +
      5,
  )
  accepted(
    book.edit([
      { edit: 'setCells', at, values: [['W'.repeat(4096)]] },
      { edit: 'setSize', columns, size: 'fit' },
    ]),
  )
  expect(pixels(book)).toBe(255 * 7 + 5)
  expect(book.edit([{ edit: 'setSize', columns, size: 1800 }])).toHaveProperty('refused', 'invalid')
  expect(book.edit([{ edit: 'setSize', rows: 'Sheet1!1:1', size: 410 }])).toHaveProperty('refused', 'invalid')
  expect(pixels(book)).toBe(255 * 7 + 5)
  book.dispose()
})
