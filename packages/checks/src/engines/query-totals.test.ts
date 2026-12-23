import { isRefusal, type Refusal } from '@office/core'
import { checkPackage, OfficePackage } from '@office/ooxml'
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
const x = 9e307
const query = '=QUERY(A1:C7,"select A,sum(B),avg(B),count(B) where C = true group by A order by sum(B) desc",1)'
const header = ['Office', 'sum Payment', 'avg Payment', 'count Payment']
const west = ['West', 1e307, 1e307, 1]
const initial = [header, ['East', x, x / 3, 4], west]
const changed = [header, west, ['East', 0, 0, 5]]

function check(book: Book) {
  const read = () => done(done(book.range('Sheet1!G1:J3')).read()).cells
  const values = () => read().map((row) => row.map((c) => c.error ?? c.value))
  done(book.recalculate(true))
  expect(values()).toEqual(initial)
  expect(read()[0]?.[0]?.formula).toBe(query)
  const revision = book.revision
  done(book.edit([{ edit: 'insertRows', before: 'Sheet1!6', values: [['East', -x, true]] }]))
  expect(values()).toEqual(changed)
  expect(book.editAt(revision, [{ edit: 'setCells', at: 'Sheet1!A6', values: [['South']] }])).toHaveProperty(
    'refused',
    'changed_since',
  )
  done(book.undo())
  expect(values()).toEqual(initial)
  done(book.redo())
  expect(values()).toEqual(changed)
}

it('N05 S02 orders hand-calculated payment groups across row insertion, snapshot and XLSX replay [cap:SH-35] [cap:FN-QUERY]', () => {
  expect(workbooks.formulas().find((one) => one.name === 'QUERY')).toMatchObject({ minimum: 2, errors: 'swallowed' })
  const book = workbooks.create('Payments', host())
  try {
    done(
      book.edit([
        {
          edit: 'setCells',
          at: 'Sheet1!A1',
          values: [
            ['Office', 'Payment', 'Paid'],
            ['East', x, true],
            ['East', x, true],
            ['East', -x, true],
            ['West', 1e307, true],
            ['East', 'pending', true],
            ['West', x, false],
          ],
        },
        { edit: 'setCells', at: 'Sheet1!G1', values: [[query]] },
      ]),
    )
    const snapshot = done(book.save())
    const bytes = done(book.exportOffice()).bytes
    expect(checkPackage(OfficePackage.open(bytes))).toEqual([])
    check(book)
    const saved = workbooks.open(snapshot, host())
    try {
      check(saved)
    } finally {
      saved.dispose()
    }
    const imported = done(workbooks.importOffice(bytes, 'Payments.xlsx', host()))
    try {
      check(imported)
    } finally {
      imported.dispose()
    }
  } finally {
    book.dispose()
  }
})
