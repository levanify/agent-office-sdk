import { expect, it } from 'vitest'
import { bytesOfText } from '@office/ooxml'
import { arrive, leaveAsCsv } from './office-file.ts'
import { openSnapshot } from './snapshot.ts'
import { emptyWorkbook } from './empty-workbook.ts'
import { cellAt, put, valueAt } from './made-file.ts'

it('T14 exchanges tab fields with embedded newlines, literal numbers and guarded text [cap:SH-76]', () => {
  const book = emptyWorkbook('Titles')
  const values = ['工場', '0012', '1', 'a\tb', 'a,b', 'one\ntwo', '"yes"', '=2+3', '']
  for (const [index, typed] of values.entries()) put(book, String.fromCharCode(65 + index) + '1', { typed })
  const first = book.sheets[0]
  if (!first) throw Error('Missing worksheet')
  const exported = leaveAsCsv(book, first.id, 'tsv')
  if ('refused' in exported) throw Error(exported.message)
  expect(exported.ending).toBe('tsv')
  expect(exported.type).toBe('text/tab-separated-values; charset=utf-8')
  expect(exported.bytes).toEqual(
    bytesOfText('\uFEFF工場\t0012\t"1"\t"a\tb"\t"a,b"\t"one\ntwo"\t"""yes"""\t\'=2+3\t""\r\n'),
  )
  const read = arrive(exported.bytes, 'Budget.tsv')
  if ('refused' in read) throw Error(read.message)
  const reopened = openSnapshot(read.snapshot)
  expect(values.map((_, i) => valueAt(reopened, String.fromCharCode(65 + i) + '1'))).toEqual(values)
  expect(cellAt(reopened, 'H1')?.formula).toBeUndefined()
})

it('T14 preserves commas and semicolons in a single-column TSV [cap:SH-76]', () => {
  const read = arrive(bytesOfText('London, UK\r\nParis, France\r\nOslo; Norway\r\n'), 'Places.TSV')
  if ('refused' in read) throw Error(read.message)
  const book = openSnapshot(read.snapshot)
  expect(['A1', 'A2', 'A3', 'B1'].map((a) => valueAt(book, a))).toEqual([
    'London, UK',
    'Paris, France',
    'Oslo; Norway',
    null,
  ])
})
