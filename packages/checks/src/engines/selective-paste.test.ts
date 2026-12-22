import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'

function done<T>(reply: T | Refusal): T {
  if (isRefusal(reply)) throw new Error(reply.message)
  return reply
}
const options = { context: shelfContext }
const budget = () => workbooks.create('Budget', options)
type Book = ReturnType<typeof budget>
const read = (book: Book, at: string) => done(done(book.range('Sheet1!' + at)).read()).cells
const values = (book: Book, at: string) => read(book, at).map((row) => row.map((cell) => cell.value ?? null))
const copies = (book: Book) => [
  workbooks.open(done(book.save()), options),
  done(workbooks.importOffice(done(book.exportOffice()).bytes, 'Budget.xlsx', options)),
]

it('S19 repeats mixed references without replacing destination notes or number formats [cap:SH-07]', () => {
  const book = budget()
  done(
    book.edit([
      {
        edit: 'setCells',
        at: 'Sheet1!A1',
        values: [
          [2, 6, 7],
          [3, '=A2+$A2+A$1+$A$1'],
          [4, 8],
          [5, 9],
        ],
      },
      { edit: 'setStyle', range: 'Sheet1!C3:D4', numberFormat: '0.00' },
      { edit: 'setNote', cell: 'Sheet1!B2', text: 'Original' },
      { edit: 'setNote', cell: 'Sheet1!C3', text: 'Target' },
    ]),
  )
  done(book.edit([{ edit: 'copyCells', from: 'Sheet1!B2', to: 'Sheet1!C3:D4', what: 'formulas' }]))
  for (const copy of copies(book)) {
    expect(values(copy, 'C3:D4')).toEqual([
      [20, 33],
      [22, 36],
    ])
    expect(read(copy, 'D4')[0]?.[0]).toMatchObject({ formula: '=C4+$A4+C$1+$A$1', shown: '36.00' })
    expect(done(copy.objects('Sheet1!C3')).objects[0]?.cell?.note).toBe('Target')
    copy.dispose()
  }
  done(book.undo())
  expect(values(book, 'C3:D4')).toEqual([
    [null, null],
    [null, null],
  ])
  done(book.redo())
  expect(values(book, 'C3:D4')).toEqual([
    [20, 33],
    [22, 36],
  ])
  book.dispose()
})
it('S19 turns a block with relative formulas and includes only visible nonempty cells on request [cap:SH-07]', () => {
  const book = budget()
  done(
    book.edit([
      {
        edit: 'setCells',
        at: 'Sheet1!A1',
        values: [
          [2, '=A1*3', 4],
          [4, '=A2*3', 7],
          [8, 9, null],
        ],
      },
      {
        edit: 'setCells',
        at: 'Sheet1!D7',
        values: [
          [11, 12],
          [13, 14],
        ],
      },
      { edit: 'copyCells', from: 'Sheet1!A1:B2', to: 'Sheet1!D4', swap: true },
      { edit: 'setHidden', rows: 'Sheet1!2:2', hidden: true },
      { edit: 'setHidden', columns: 'Sheet1!B:B', hidden: true },
      { edit: 'copyCells', from: 'Sheet1!A1:C3', to: 'Sheet1!D7', what: 'values', skipBlanks: true, visibleOnly: true },
    ]),
  )
  for (const copy of copies(book)) {
    expect(values(copy, 'D4:E5')).toEqual([
      [2, 4],
      [6, 12],
    ])
    expect(read(copy, 'D5:E5')[0]?.map((cell) => cell.formula)).toEqual(['=D4*3', '=E4*3'])
    expect(values(copy, 'D7:E8')).toEqual([
      [2, 4],
      [8, 14],
    ])
    copy.dispose()
  }
  book.dispose()
})
it('S19 combines numbers with both a constant and a live target formula in all four directions [cap:SH-07]', () => {
  const book = budget()
  done(book.edit([{ edit: 'setCells', at: 'Sheet1!A1', values: [[4, 12, '=6*2']] }]))
  for (const [combine, answer] of [
    ['add', 16],
    ['subtract', 8],
    ['multiply', 48],
    ['divide', 3],
  ] as const) {
    done(book.edit([{ edit: 'copyCells', from: 'Sheet1!A1', to: 'Sheet1!B1:C1', what: 'values', combine }]))
    expect(values(book, 'B1:C1')).toEqual([[answer, answer]])
    expect(read(book, 'C1')[0]?.[0]?.formula).toContain('6*2')
    done(book.undo())
    expect(values(book, 'B1:C1')).toEqual([[12, 12]])
    expect(read(book, 'C1')[0]?.[0]?.formula).toBe('=6*2')
  }
  book.dispose()
})
