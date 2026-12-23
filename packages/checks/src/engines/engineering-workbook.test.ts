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
function exercise(book: Book) {
  const output = done(book.range('Sheet1!E1:I1'))
  const row = () =>
    done(output.read())
      .cells.flat()
      .map((cell) => cell.error ?? cell.value)
  const original = [10, '3+4j', '25', '3+4j', '#N/A']
  const changed = [20, '5-12i', '169', '#VALUE!', '#N/A']
  done(book.recalculate(true))
  expect(row()).toEqual(original)
  done(done(book.range('Sheet1!A1:D1')).set([[72, 5, -12, 'i']]))
  expect(row()).toEqual(changed)
  done(book.undo())
  expect(row()).toEqual(original)
  done(book.redo())
  expect(row()).toEqual(changed)
  done(book.undo())
  expect(row()).toEqual(original)
}
it('N05 discovers and edits compound speed and complex identities through a workbook and XLSX [cap:SH-43] [cap:FN-CONVERT] [cap:FN-COMPLEX] [cap:FN-IMPRODUCT] [cap:FN-IMCONJUGATE] [cap:FN-IMDIV]', () => {
  const catalog = workbooks.formulas()
  for (const [name, minimum] of Object.entries({ CONVERT: 3, COMPLEX: 2, IMPRODUCT: 1, IMCONJUGATE: 1, IMDIV: 2 })) {
    expect(catalog.find((entry) => entry.name === name)).toMatchObject({ minimum, returns: 'one', errors: 'passed' })
  }
  const book = workbooks.create('Measurements', host())
  try {
    done(
      book.edit([
        {
          edit: 'setCells',
          at: 'Sheet1!A1',
          values: [
            [
              36,
              3,
              4,
              'j',
              '=CONVERT(A1,"km/h","m/s")',
              '=COMPLEX(B1,C1,D1)',
              '=IMPRODUCT(F1,IMCONJUGATE(F1))',
              '=IMDIV(IMPRODUCT(F1,"j"),"j")',
              '=CONVERT(A1,"m","g")',
            ],
          ],
        },
      ]),
    )
    exercise(book)
    const bytes = done(book.exportOffice()).bytes
    expect(checkPackage(OfficePackage.open(bytes))).toEqual([])
    const saved = workbooks.open(done(book.save()), host())
    try {
      exercise(saved)
    } finally {
      saved.dispose()
    }
    const imported = done(workbooks.importOffice(bytes, 'Measurements.xlsx', host()))
    try {
      exercise(imported)
    } finally {
      imported.dispose()
    }
  } finally {
    book.dispose()
  }
})
