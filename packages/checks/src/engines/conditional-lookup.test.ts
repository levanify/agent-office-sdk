import { isRefusal, type Refusal } from '@office/core'
import { attribute, child, checkPackage, everyElement, OfficePackage, textOf } from '@office/ooxml'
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
const initial = ['2024-02-29', 'standard', 20, 20, 25, 'standard']
const switched = ['1,234.50', 'missing', 25, 25, 25, 'premium']

function readBack(book: Book) {
  const range = done(book.range('Sheet1!E1:J1'))
  const values = () => done(range.read()).cells.flatMap((row) => row.map((cell) => cell.error ?? cell.value))
  done(book.recalculate(true))
  expect(values()).toEqual(initial)
  const before = book.revision
  const change = (key: number) => book.editAt(before, [{ edit: 'setCells', at: 'Sheet1!D1', values: [[key]] }])
  done(change(3))
  expect(values()).toEqual(switched)
  expect(change(4)).toHaveProperty('refused', 'changed_since')
  expect(values()).toEqual(switched)
  done(book.undo())
  expect(values()).toEqual(initial)
  done(book.redo())
  expect(values()).toEqual(switched)
  done(book.undo())
}

it('N05 recalculates dates and payment bands from the same edited key in snapshots and XLSX [cap:SH-32] [cap:SH-33]', () => {
  const names = workbooks.formulas().map((item) => item.name)
  for (const name of ['IF', 'TEXT', 'DATE', 'XLOOKUP', 'VLOOKUP', 'INDEX', 'MATCH']) expect(names).toContain(name)
  const book = workbooks.create('Schedule', host())
  try {
    done(
      book.edit([
        {
          edit: 'setCells',
          at: 'Sheet1!A1',
          values: [
            [1, 'basic', 10],
            [2, 'standard', 20],
            [2, 'renewal', 25],
            [4, 'premium', 40],
          ],
        },
        {
          edit: 'setCells',
          at: 'Sheet1!D1',
          values: [
            [
              2,
              '=IF(D1=2,TEXT(DATE(2024,3,0),"yyyy-mm-dd"),TEXT(1234.5,"#,##0.00"))',
              '=XLOOKUP(D1,A1:A4,B1:B4,"missing")',
              '=IF(D1=2,VLOOKUP(D1,A1:C4,3,FALSE),VLOOKUP(D1,A1:C4,3,TRUE))',
              '=INDEX(C1:C4,MATCH(D1,A1:A4,IF(D1=2,0,1)))',
              '=XLOOKUP(D1,A1:A4,C1:C4,1/0,-1,-1)',
              '=XLOOKUP(D1,A1:A4,B1:B4,1/0,1,1)',
            ],
          ],
        },
      ]),
    )
    readBack(book)
    const bytes = done(book.exportOffice()).bytes
    const pack = OfficePackage.open(bytes)
    expect(checkPackage(pack)).toEqual([])
    const xml = pack.xml('xl/worksheets/sheet1.xml')
    if (!xml) throw new Error('Missing schedule')
    const cells = [...everyElement(xml)].filter((e) => e.name === 'c' && child(e, 'f') !== undefined)
    expect(cells.map((e) => attribute(e, 'r'))).toEqual(['E1', 'F1', 'G1', 'H1', 'I1', 'J1'])
    expect(cells.map((e) => textOf(child(e, 'v')))).toEqual(initial.map(String))
    const saved = workbooks.open(done(book.save()), host())
    try {
      readBack(saved)
    } finally {
      saved.dispose()
    }
    const opened = done(workbooks.importOffice(bytes, 'Schedule.xlsx', host()))
    try {
      readBack(opened)
    } finally {
      opened.dispose()
    }
  } finally {
    book.dispose()
  }
})
