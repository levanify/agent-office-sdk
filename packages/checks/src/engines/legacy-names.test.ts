import { isRefusal, type Refusal } from '@office/core'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'
import { oldWorkbook, streamsIn } from './old-workbook.ts'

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
const read = (book: Book, at: string) => value(value(book.range(at)).read()).cells[0]?.map((c) => c.error ?? c.value)
function sample() {
  const book = workbooks.create('Cash', host())
  value(
    book.edit([
      { edit: 'addSheet', name: 'Plan A' },
      { edit: 'setCells', at: "'Plan A'!A1", values: [[3, 7, 2]] },
      { edit: 'setName', name: 'Amounts', means: "='Plan A'!$A$1:$B$1" },
      { edit: 'setName', name: 'RateFactor', means: "='Plan A'!$C$1" },
      { edit: 'setCells', at: 'Sheet1!A1', values: [['=SUM(Amounts)', '=RateFactor*3', '=SUM(amounts)*RateFactor']] },
    ]),
  )
  return book
}
function names(bytes: Uint8Array) {
  const book = Buffer.from(streamsIn(bytes)?.get('Workbook') ?? [])
  const kinds: number[] = []
  for (let i = 0; i + 4 <= book.length;) {
    const type = book.readUInt16LE(i),
      size = book.readUInt16LE(i + 2)
    if (type === 10) break
    if (type === 0x18) {
      const first = i + 4
      const amount = book.readUInt8(first + 3)
      const encoding = book.readUInt8(first + 14)
      kinds.push(book.readUInt8(first + 15 + amount * (encoding === 1 ? 2 : 1)))
    }
    i += size + 4
  }
  return kinds
}
it('F02 keeps named XLS cells and ranges live across edits and XLSX reopening [cap:SH-74] [cap:SH-75]', () => {
  const book = sample()
  try {
    expect(read(book, 'Sheet1!A1:C1')).toEqual([10, 6, 20])
    const binary = value(book.exportXls())
    expect(names(binary.bytes).toSorted((a, b) => a - b)).toEqual([0x3a, 0x3b])
    expect(oldWorkbook(binary.bytes)?.sheets[0]?.results.size).toBe(3)
    const loaded = value(workbooks.importOffice(binary.bytes, 'Cash.xls', host()))
    try {
      value(value(loaded.range("'Plan A'!A1")).set([[10]]))
      expect(read(loaded, 'Sheet1!A1:C1')).toEqual([17, 6, 34])
      const modern = value(workbooks.importOffice(value(loaded.exportOffice()).bytes, 'Cash.xlsx', host()))
      try {
        value(value(modern.range("'Plan A'!C1")).set([[5]]))
        expect(read(modern, 'Sheet1!A1:C1')).toEqual([17, 15, 85])
      } finally {
        modern.dispose()
      }
    } finally {
      loaded.dispose()
    }
  } finally {
    book.dispose()
  }
})
it('F11 scopes binary names to the copied worksheet and omits definitions from numbers-only copies [cap:SH-75]', () => {
  const book = sample()
  try {
    const selected = value(book.exportXls('full', 'Sheet1'))
    expect(names(selected.bytes)).toEqual([])
    expect(selected.notes?.join(' ')).toMatch(/cached/i)
    expect(oldWorkbook(selected.bytes)?.sheets[0]?.results.size).toBe(0)
    expect(names(value(book.exportXls('numbers')).bytes)).toEqual([])
    expect(names(value(book.exportXls('full', 'Plan A')).bytes).toSorted((a, b) => a - b)).toEqual([0x3a, 0x3b])
  } finally {
    book.dispose()
  }
})
