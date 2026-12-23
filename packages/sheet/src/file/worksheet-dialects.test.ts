import { bytesOfText } from '@office/ooxml'
import { expect, it } from 'vitest'
import { arrive, leaveAsCsv } from './office-file.ts'
import { emptyWorkbook } from './empty-workbook.ts'
import { cellAt, put, putFormula, valueAt } from './made-file.ts'
import { openSnapshot } from './snapshot.ts'

interface Settings {
  readonly encoding: 'utf-8' | 'utf-16le'
  readonly locale: 'en-US' | 'de-DE'
}
const send: (
  ...args: [Parameters<typeof leaveAsCsv>[0], Parameters<typeof leaveAsCsv>[1], 'csv' | 'tsv', Settings]
) => ReturnType<typeof leaveAsCsv> = leaveAsCsv
const receive: (
  bytes: Uint8Array,
  name: string,
  options: Settings & { readonly delimiter: 'comma' | 'tab' },
) => ReturnType<typeof arrive> = arrive
function little(text: string) {
  return Uint8Array.from(
    Array.from({ length: text.length }, (_, index) => text.charCodeAt(index)).flatMap((code) => [
      code & 255,
      code >> 8,
    ]),
  )
}
it('T14 exports localized worksheet results as comma or tab separated UTF-16LE and UTF-8 and reopens literal text [cap:SH-76]', () => {
  const book = emptyWorkbook('Rates')
  const first = book.sheets[0]
  if (!first) throw Error('Expected a worksheet')
  const values = [1.25, '1,25', "'1,25", '0031', '☘🛶', 'A,"B"\tC\nD', '=2+2', null, '', -2.5]
  for (const [i, typed] of values.entries()) put(book, String.fromCharCode(65 + i) + '1', { typed })
  putFormula(book, 'K1', '=A1*2', { state: 'calculated', value: 2.5 })
  for (const encoding of ['utf-16le', 'utf-8'] as const)
    for (const format of ['csv', 'tsv'] as const) {
      const options = { encoding, locale: 'de-DE' } as const
      const exported = send(book, first.id, format, options)
      if ('refused' in exported) throw Error(exported.message)
      expect(exported.type).toBe(
        (format === 'csv' ? 'text/csv' : 'text/tab-separated-values') + '; charset=' + encoding,
      )
      const fields = [
        '"1,25"',
        `"'1,25"`,
        `"''1,25"`,
        '0031',
        '☘🛶',
        '"A,""B""\tC\nD"',
        "'=2+2",
        '',
        '""',
        '"-2,5"',
        '"2,5"',
      ]
      const text = '\uFEFF' + fields.join(format === 'csv' ? ',' : '\t') + '\r\n'
      expect(exported.bytes).toEqual(encoding === 'utf-8' ? bytesOfText(text) : little(text))
      const imported = receive(exported.bytes, 'Book.' + format, {
        ...options,
        delimiter: format === 'csv' ? 'comma' : 'tab',
      })
      if ('refused' in imported) throw Error(imported.message)
      const result = openSnapshot(imported.snapshot)
      expect(Array.from({ length: 11 }, (_, i) => valueAt(result, String.fromCharCode(65 + i) + '1'))).toEqual([
        ...values,
        2.5,
      ])
      expect(cellAt(result, 'G1')?.formula).toBeUndefined()
      expect(cellAt(result, 'K1')?.formula).toBeUndefined()
    }
})
it('T14 uses the requested delimiter and locale when a decimal looks like a thousands group [cap:SH-76]', () => {
  const input = bytesOfText('1.234\t010\tLondon, UK, West, Unit 2')
  for (const locale of ['de-DE', 'en-US'] as const) {
    const imported = receive(input, 'Ambiguous.csv', { delimiter: 'tab', locale, encoding: 'utf-8' })
    if ('refused' in imported) throw Error(imported.message)
    const result = openSnapshot(imported.snapshot)
    expect(['A1', 'B1', 'C1'].map((at) => valueAt(result, at))).toEqual([
      locale === 'de-DE' ? 1234 : 1.234,
      '010',
      'London, UK, West, Unit 2',
    ])
  }
})
it('T14 refuses conflicting marks and separator declarations or malformed text in explicit mode [cap:SH-76]', () => {
  const options = { delimiter: 'tab', locale: 'en-US', encoding: 'utf-8' } as const
  for (const bytes of [little('\uFEFFOK'), Uint8Array.from([0xc3, 0x28]), bytesOfText('sep=,\n1,2'), little('ABC')])
    expect(receive(bytes, 'Text.tsv', options)).toMatchObject({ refused: 'invalid' })
  for (const bytes of [
    bytesOfText('OK'),
    little('OK'),
    little('\uFEFF\uD800'),
    little('\uFEFF\uDC00'),
    Uint8Array.from([0xff, 0xfe, 65]),
    Uint8Array.from([0xfe, 0xff, 0, 65]),
  ])
    expect(receive(bytes, 'Text.tsv', { ...options, encoding: 'utf-16le' })).toMatchObject({ refused: 'invalid' })
})
