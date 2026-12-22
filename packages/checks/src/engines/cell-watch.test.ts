import { isRefusal, type Refusal } from '@office/core'
import { attribute, checkPackage, everyElement, OfficePackage } from '@office/ooxml'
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
const cells = (book: Book, at: string) => done(done(book.range('Sheet1!' + at)).read()).cells

const add = { edit: 'setCellWatch' as const, cell: 'Sheet1!B2', watched: true }
const watch = (book: Book, at: string) => cells(book, at)[0]?.[0]
function check(book: Book, at: string) {
  expect(watch(book, at)).toHaveProperty('watched', true)
  expect(done(book.outline()).outline).toContainEqual({ place: 'Sheet1!' + at, title: 'Watched cell' })
}
it('L05 S02 stores a watch in the native view and follows its target through edits, undo and reload [cap:SH-46] [cap:CMD-SPREADSHEET-SET-CELL-WATCH]', () => {
  const book = workbooks.create('Watch', host())
  try {
    done(book.edit([{ edit: 'setCells', at: 'Sheet1!A2', values: [[7, '=A2*3']] }]))
    const ready = book.revision
    const result = book.edit([add])
    expect(result).not.toHaveProperty('refused')
    done(result)
    check(book, 'B2')
    expect(book.editAt(ready, [{ ...add, watched: false }])).toHaveProperty('refused', 'changed_since')
    expect(watch(book, 'B2')).toMatchObject({ value: 21, formula: '=A2*3' })
    done(book.edit([{ edit: 'insertRows', before: 'Sheet1!2', count: 1 }]))
    expect(watch(book, 'B2')).not.toHaveProperty('watched')
    check(book, 'B3')
    done(book.edit([{ edit: 'setCells', at: 'Sheet1!A3', values: [[5]] }]))
    expect(watch(book, 'B3')).toMatchObject({ value: 15, watched: true })
    const snapshot = workbooks.open(done(book.save()), host())
    try {
      check(snapshot, 'B3')
    } finally {
      snapshot.dispose()
    }
    const file = done(book.exportOffice()).bytes,
      pack = OfficePackage.open(file)
    expect(checkPackage(pack)).toEqual([])
    const xml = pack.xml('xl/worksheets/sheet1.xml')
    if (!xml) throw new Error('Missing sheet')
    expect([...everyElement(xml)].filter((n) => n.name === 'cellWatch').map((n) => attribute(n, 'r'))).toEqual(['B3'])
    const copy = done(workbooks.importOffice(file, 'Watch.xlsx', host()))
    try {
      check(copy, 'B3')
      done(copy.edit([{ ...add, cell: 'Sheet1!B3', watched: false }]))
      expect(watch(copy, 'B3')).not.toHaveProperty('watched')
      done(copy.undo())
      check(copy, 'B3')
      done(copy.redo())
      expect(watch(copy, 'B3')).not.toHaveProperty('watched')
      const empty = done(workbooks.importOffice(done(copy.exportOffice()).bytes, 'Empty.xlsx', host()))
      try {
        expect(watch(empty, 'B3')).not.toHaveProperty('watched')
      } finally {
        empty.dispose()
      }
    } finally {
      copy.dispose()
    }
    done(book.edit([{ edit: 'deleteRows', rows: 'Sheet1!3:3' }]))
    expect(done(book.outline()).outline.some((r) => r.title === 'Watched cell')).toBe(false)
    done(book.undo())
    check(book, 'B3')
  } finally {
    book.dispose()
  }
})
it('L05 S18 refuses duplicate and protected watch changes without materializing a blank target [cap:SH-46] [cap:CMD-SPREADSHEET-SET-CELL-WATCH]', () => {
  const book = workbooks.create('Watch', host())
  try {
    const remove = { ...add, watched: false }
    expect(book.edit([remove])).toHaveProperty('refused', 'nothing_to_change')
    expect(book.edit([{ ...add, cell: 'Sheet1!B2:B4' }])).toHaveProperty('refused', 'invalid')
    done(book.edit([add]))
    expect(watch(book, 'B2')).toMatchObject({ state: 'empty', watched: true })
    expect(book.edit([add])).toHaveProperty('refused', 'nothing_to_change')
    done(book.edit([{ edit: 'protectSheet', sheet: 'Sheet1', on: true }]))
    const before = done(book.save())
    expect(book.edit([remove])).toHaveProperty('refused', 'not_allowed')
    expect(done(book.save())).toEqual(before)
    done(book.undo())
    done(book.edit([remove]))
    expect(watch(book, 'B2')).not.toHaveProperty('watched')
  } finally {
    book.dispose()
  }
})
