import { isRefusal, type Refusal } from '@office/core'
import { attribute, child, OfficePackage } from '@office/ooxml'
import { workbooks } from '@office/sheet'
import { Schema } from 'effect'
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
const values = (book: Book, at: string) => cells(book, at).map((row) => row.map((c) => c.error ?? c.value ?? null))

it('N10 reports the measured last-round change for converged and exhausted components on typed reads [cap:SH-45]', () => {
  const book = workbooks.create('Iterations', host())
  try {
    done(book.edit([{ edit: 'setCalculation', loops: true, loopCount: 7, loopChange: 0.2 }]))
    done(book.edit([{ edit: 'setCells', at: 'Sheet1!A1', values: [['=A1/2+1', '=B1+1', '=A1*2', 9]] }]))
    expect(values(book, 'A1:D1')).toEqual([[1.875, 7, 3.75, 9]])
    const [a, b, c, d] = cells(book, 'A1:D1')[0] ?? []
    expect(a).toHaveProperty('iteration', { state: 'converged', rounds: 4, residual: 0.125 })
    expect(b).toHaveProperty('iteration', { state: 'limit', rounds: 7, residual: 1 })
    expect(c).not.toHaveProperty('iteration')
    expect(d).not.toHaveProperty('iteration')
    const file = done(book.exportOffice()).bytes
    const calc = child(OfficePackage.open(file).xml('xl/workbook.xml'), 'calcPr')
    expect(Number(attribute(calc, 'iterateCount'))).toBe(7)
    expect(Number(attribute(calc, 'iterateDelta'))).toBe(0.2)
    const imported = done(workbooks.importOffice(file, 'Iterations.xlsx', host()))
    try {
      done(imported.edit([{ edit: 'setCells', at: 'Sheet1!B1', values: [['=B1+2']] }]))
      expect(cells(imported, 'B1')[0]?.[0]).toHaveProperty('iteration', { state: 'limit', rounds: 7, residual: 2 })
    } finally {
      imported.dispose()
    }
    done(book.edit([{ edit: 'setCells', at: 'Sheet1!A1', values: [['=4+1', '=D1/3']] }]))
    for (const cell of cells(book, 'A1:B1').flat()) expect(cell).not.toHaveProperty('iteration')
  } finally {
    book.dispose()
  }
})
it('N10 S10 distinguishes a two-cell loop from its consumers and measures its stable fixed points [cap:SH-45]', () => {
  const book = workbooks.create('Roots', host())
  try {
    done(book.edit([{ edit: 'setCalculation', loops: true, loopCount: 100, loopChange: 1e-7 }]))
    done(book.edit([{ edit: 'setCells', at: 'Sheet1!A1', values: [['=(B1+1)/2', '=A1/2', '=B1+2', 1, 10]] }]))
    expect(values(book, 'A1:C1')).toEqual([
      [expect.closeTo(2 / 3, 6), expect.closeTo(1 / 3, 6), expect.closeTo(7 / 3, 6)],
    ])
    const [first, second, third] = cells(book, 'A1:C1')[0] ?? []
    expect(first).toMatchObject({ iteration: { state: 'converged' } })
    const { iteration } = Schema.decodeUnknownSync(
      Schema.Struct({
        iteration: Schema.Struct({
          state: Schema.Literal('converged'),
          rounds: Schema.Int.check(Schema.isGreaterThan(0)),
          residual: Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThan(1e-7)),
        }),
      }),
    )(first)
    expect(second).toHaveProperty('iteration', iteration)
    expect(third).not.toHaveProperty('iteration')
    done(book.edit([{ edit: 'setCells', at: 'Sheet1!D1', values: [['=IF(D1>5,10,1)', '=IF(E1>5,10,1)']] }]))
    const [d, e] = cells(book, 'D1:E1')[0] ?? []
    for (const cell of [d, e]) expect(cell).toMatchObject({ iteration: { state: 'converged', residual: 0 } })
  } finally {
    book.dispose()
  }
})
it('N12 N10 leaves the original workbook untouched on a refused bounded payment solve and restores accepted changes [cap:SH-61]', () => {
  const book = workbooks.create('Loan', host())
  try {
    done(book.edit([{ edit: 'setCells', at: 'Sheet1!A1', values: [[1200, '=PMT(0,12,-A1)', 3, '=C1*2']] }]))
    const solve = {
      edit: 'goalSeek' as const,
      result: 'Sheet1!B1',
      wanted: 175,
      input: 'Sheet1!A1',
      from: 0,
      to: 3000,
      tries: 80,
      close: 1e-9,
    }
    const before = done(book.save()),
      revision = book.revision
    for (const [patch, refused] of [
      [{ from: 3001 }, 'invalid'],
      [{ close: 0 }, 'invalid'],
      [{ tries: 1001 }, 'invalid'],
      [{ input: 'Sheet1!C1' }, 'not_connected'],
      [{ wanted: 300 }, 'not_found'],
    ] as const) {
      expect(book.edit([{ ...solve, ...patch }])).toHaveProperty('refused', refused)
      expect(book.revision).toBe(revision)
      expect(done(book.save())).toEqual(before)
    }
    done(book.edit([solve]))
    const read = () => values(book, 'A1:D1')
    const solved = read()
    expect(solved).toEqual([[expect.closeTo(2100, 6), expect.closeTo(175, 8), 3, 6]])
    done(book.undo())
    expect(read()).toEqual([[1200, 100, 3, 6]])
    done(book.redo())
    expect(read()).toEqual(solved)
    const imported = done(workbooks.importOffice(done(book.exportOffice()).bytes, 'Loan.xlsx', host()))
    try {
      expect(values(imported, 'A1:D1')).toEqual(solved)
    } finally {
      imported.dispose()
    }
  } finally {
    book.dispose()
  }
})
