import { isRefusal, type Refusal } from '@office/core'
import { OfficePackage, bytesOfText, textOfBytes } from '@office/ooxml'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'
import { oldWorkbook } from './old-workbook.ts'

function host() {
  let count = 0
  return {
    context: () => ({
      now: '2026-12-20T11:00:00.000Z',
      author: 'owner',
      ids: { next: () => 'row' + ++count },
      linked: () => undefined,
      upload: () => undefined,
    }),
  }
}
function value<T>(item: T | Refusal): T {
  if (isRefusal(item)) throw Error(item.message)
  return item
}
type Book = ReturnType<typeof workbooks.create>
function imported(source: Book) {
  try {
    const pack = OfficePackage.open(value(source.exportOffice()).bytes)
    const path = 'xl/worksheets/sheet1.xml'
    const xml = textOfBytes(pack.bytes(path) ?? new Uint8Array())
      .replace('701=TRUE', 'active=TRUE')
      .replace('702&lt;5', 'Years&lt;5')
      .replace('703/6=4', 'Count/6=4')
      .replace('704&gt;6', 'YEARS&gt;6')
      .replace('704>6', 'YEARS>6')
      .replace('705&gt;7', 'todayCount&gt;7')
      .replace('705>7', 'todayCount>7')
    pack.setBytes(path, bytesOfText(xml))
    const result = value(workbooks.importOffice(pack.save(), 'Criteria.xlsx', host()))
    value(result.recalculate())
    return result
  } finally {
    source.dispose()
  }
}
const read = (book: Book, at: string) => value(value(book.range(at)).read()).cells[0]?.map((c) => c.error ?? c.value)
it('N05 preserves XLS field operands independently of their standalone errors through recalculation and edits [cap:SH-75]', () => {
  const source = workbooks.create('Roster', host())
  value(
    source.edit([
      {
        edit: 'setCells',
        at: 'Sheet1!A1',
        values: [
          ['Team', 'Years', 'Count', 'Active'],
          ['Gold', 1, 12, false],
          ['Teal', 6, 18, true],
          ['Red', 7, 24, false],
        ],
      },
      {
        edit: 'setCells',
        at: 'Sheet1!F1',
        values: [
          ['Formula', 'Formula', 'Formula', 'Formula'],
          ['=701=TRUE', '=702<5', '=703/6=4', '=704>6'],
          ['=DGET(A1:D4,1,F1:F2)', '=DGET(A1:D4,1,G1:G2)', '=DGET(A1:D4,1,H1:H2)', '=DGET(A1:D4,1,I1:I2)'],
        ],
      },
    ]),
  )
  const book = imported(source)
  try {
    const results = ['Teal', 'Gold', 'Red', 'Red']
    expect(read(book, 'Sheet1!F3:I3')).toEqual(results)
    const output = value(book.exportXls())
    const copy = value(workbooks.importOffice(output.bytes, 'Roster.xls', host()))
    try {
      expect(read(copy, 'Sheet1!F3:I3')).toEqual(results)
      value(copy.recalculate())
      expect(read(copy, 'Sheet1!F3:I3')).toEqual(results)
      expect(read(copy, 'Sheet1!F2:I2')).toEqual(Array.from({ length: 4 }, () => '#NAME?'))
      expect(oldWorkbook(output.bytes)?.sheets[0]?.results.size).toBe(8)
      value(value(copy.range('Sheet1!A4')).set([['Orange']]))
      expect(read(copy, 'Sheet1!F3:I3')).toEqual(['Teal', 'Gold', 'Orange', 'Orange'])
      value(copy.undo())
      expect(read(copy, 'Sheet1!F3:I3')).toEqual(results)
    } finally {
      copy.dispose()
    }
  } finally {
    book.dispose()
  }
})
it('F11 keeps an actual defined name distinct from an unbound field in XLS [cap:SH-75]', () => {
  const source = workbooks.create('Totals', host())
  value(
    source.edit([
      { edit: 'setName', name: 'Years', means: '=8' },
      { edit: 'setCells', at: 'Sheet1!A1', values: [['=Years<5', '=705>7']] },
    ]),
  )
  const book = imported(source)
  try {
    expect(read(book, 'Sheet1!A1:B1')).toEqual([false, '#NAME?'])
    const output = value(book.exportXls())
    expect(output.notes?.join(' ')).toMatch(/cached/i)
    const copy = value(workbooks.importOffice(output.bytes, 'Totals.xls', host()))
    try {
      value(copy.recalculate())
      expect(read(copy, 'Sheet1!A1:B1')).toEqual([false, '#NAME?'])
      const stored = oldWorkbook(output.bytes)?.sheets[0]?.results
      expect(stored?.has('1/1')).toBe(false)
      expect(stored?.get('1/2')).toBe('#NAME?')
    } finally {
      copy.dispose()
    }
  } finally {
    book.dispose()
  }
})
