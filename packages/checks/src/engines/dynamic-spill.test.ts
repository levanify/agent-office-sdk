import { isRefusal, type Refusal } from '@office/core'
import { OfficePackage, checkPackage } from '@office/ooxml'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'

function host() {
  let next = 0
  return {
    context: () => ({
      now: '2026-12-20T09:00:00.000Z',
      author: 'local',
      ids: { next: () => 'local' + ++next },
      linked: () => undefined,
      upload: () => undefined,
    }),
  }
}
function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
type Book = ReturnType<typeof workbooks.create>
const read = (book: Book, place: string) => done(done(book.range('Sheet1!' + place)).read()).cells
const values = (book: Book, place: string) =>
  read(book, place).map((row) => row.map((cell) => cell.error ?? cell.value ?? null))
const first = (book: Book, at: string) => read(book, at)[0]?.[0]
const origin = '=SORT(UNIQUE(FILTER(A1:A5,A1:A5>1)))'

function recover(book: Book) {
  expect(values(book, 'C1:F3')).toEqual([
    ['#SPILL!', '#REF!', '#REF!', '#REF!'],
    ['', null, null, null],
    [0, null, null, null],
  ])
  expect(first(book, 'C1')).toMatchObject({ formula: origin, error: '#SPILL!', spillBlocker: 'C2' })
  expect(first(book, 'F1')).not.toHaveProperty('spillBlocker')
  const clear = (at: string) => done(book.edit([{ edit: 'clearCells', range: 'Sheet1!' + at }]))
  clear('C2')
  expect(first(book, 'C1')).toHaveProperty('spillBlocker', 'C3')
  expect(values(book, 'C2:C3')).toEqual([[null], [0]])
  clear('C3')
  const full = [
    [3, 3, 1, 17],
    [5, null, null, null],
    [9, null, null, null],
  ]
  expect(values(book, 'C1:F3')).toEqual(full)
  expect(first(book, 'C1')).not.toHaveProperty('spillBlocker')
  done(book.undo())
  expect(first(book, 'C1')).toHaveProperty('spillBlocker', 'C3')
  done(book.redo())
  expect(values(book, 'C1:F3')).toEqual(full)
  const before = book.revision
  const replace = (n: number) => book.editAt(before, [{ edit: 'setCells', at: 'Sheet1!A5', values: [[n]] }])
  done(replace(3))
  expect(values(book, 'C1:F3')).toEqual([
    [3, 2, 1, 12],
    [9, null, null, null],
    [null, null, null, null],
  ])
  expect(replace(7)).toHaveProperty('refused', 'changed_since')
  done(book.undo())
  expect(values(book, 'C1:F3')).toEqual(full)
}

it('N12 finds the first hidden obstruction and restores the sorted spill and its consumers after reopening [cap:SH-34] [cap:SH-38] [cap:SH-39]', () => {
  const book = workbooks.create('Items', host())
  try {
    done(
      book.edit([
        { edit: 'setCells', at: 'Sheet1!A1', values: [[9], [1], [9], [3], [5]] },
        { edit: 'setCells', at: 'Sheet1!C3', values: [[0]] },
        { edit: 'setCells', at: 'Sheet1!C2', values: [['=""']] },
        { edit: 'setCells', at: 'Sheet1!C1', values: [[origin, '=ROWS(C1#)', '=COLUMNS(C1#)', '=SUM(C1#)']] },
      ]),
    )
    const snapshot = done(book.save())
    const file = done(book.exportOffice()).bytes
    expect(checkPackage(OfficePackage.open(file))).toEqual([])
    recover(book)
    const saved = workbooks.open(snapshot, host())
    try {
      recover(saved)
    } finally {
      saved.dispose()
    }
    const opened = done(workbooks.importOffice(file, 'Items.xlsx', host()))
    try {
      recover(opened)
    } finally {
      opened.dispose()
    }
  } finally {
    book.dispose()
  }
})

it('N12 reports the first merged intersection and moves a later obstruction when a row is inserted [cap:SH-38]', () => {
  const book = workbooks.create('Blocks', host())
  try {
    done(
      book.edit([
        { edit: 'mergeCells', range: 'Sheet1!B3:D3', how: 'merge' },
        { edit: 'setCells', at: 'Sheet1!D4', values: [['keep']] },
        { edit: 'setCells', at: 'Sheet1!C2', values: [['=SEQUENCE(4,2)']] },
      ]),
    )
    const at = () => first(book, 'C2')
    expect(at()).toMatchObject({ error: '#SPILL!', spillBlocker: 'C3' })
    done(book.edit([{ edit: 'mergeCells', range: 'Sheet1!B3:D3', how: 'split' }]))
    expect(at()).toHaveProperty('spillBlocker', 'D4')
    done(book.edit([{ edit: 'insertRows', before: 'Sheet1!3', count: 1 }]))
    expect(at()).toHaveProperty('spillBlocker', 'D5')
    done(book.undo())
    expect(at()).toHaveProperty('spillBlocker', 'D4')
    done(book.edit([{ edit: 'clearCells', range: 'Sheet1!D4' }]))
    expect(values(book, 'C2:D5')).toEqual([
      [1, 2],
      [3, 4],
      [5, 6],
      [7, 8],
    ])
  } finally {
    book.dispose()
  }
})

it('N12 identifies a competing spill without naming a propagated error or a worksheet edge as a cell [cap:SH-38]', () => {
  const book = workbooks.create('Competing', host())
  try {
    done(book.edit([{ edit: 'setCells', at: 'Sheet1!B1', values: [['=SEQUENCE(2)']] }]))
    done(
      book.edit([
        { edit: 'setCells', at: 'Sheet1!A2', values: [['=SEQUENCE(1,2)']] },
        { edit: 'setCells', at: 'Sheet1!D1', values: [['=SUM(A2,B1)']] },
        { edit: 'setCells', at: 'Sheet1!XFD1', values: [['=SEQUENCE(1,2)']] },
      ]),
    )
    expect(first(book, 'A2')).toMatchObject({ error: '#SPILL!', spillBlocker: 'B2' })
    for (const cell of ['D1', 'XFD1']) {
      expect(first(book, cell)).toHaveProperty('error', '#SPILL!')
      expect(first(book, cell)).not.toHaveProperty('spillBlocker')
    }
    done(book.edit([{ edit: 'clearCells', range: 'Sheet1!B1' }]))
    expect(values(book, 'A2:B2')).toEqual([[1, 2]])
    expect(first(book, 'A2')).not.toHaveProperty('spillBlocker')
  } finally {
    book.dispose()
  }
})
