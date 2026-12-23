import { isRefusal, type Refusal } from '@office/core'
import { attribute, checkPackage, child, everyElement, OfficePackage, textOf } from '@office/ooxml'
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
const answers = [-0.25709941092948996, -2060.1109115775994, 69860.55776110795, -565.3937965141264]
const formulas = ['IRR(A1:A4)', 'NPV(0.2233,B1:B4)', 'PV(0.01,15,-4983,C1,1)', 'PMT(0.0898,2,1000,100,D1)']
const rounded = (value: unknown) => (typeof value === 'number' ? value.toPrecision(12) : value)

function checkCaches(bytes: Uint8Array) {
  const pack = OfficePackage.open(bytes)
  expect(checkPackage(pack)).toEqual([])
  const sheet = pack.xml('xl/worksheets/sheet1.xml')
  if (!sheet) throw new Error('Missing cash-flow sheet')
  const cells = [...everyElement(sheet)].filter((e) => e.name === 'c' && child(e, 'f') !== undefined)
  expect(cells.map((cell) => attribute(cell, 'r'))).toEqual(['E1', 'F1', 'G1', 'H1'])
  expect(cells.map((cell) => textOf(child(cell, 'f')))).toEqual(formulas)
  expect(cells.map((cell) => rounded(Number(textOf(child(cell, 'v')))))).toEqual(answers.map(rounded))
}

function checkChanges(book: Book) {
  const output = done(book.range('Sheet1!E1:H1'))
  const read = () =>
    done(output.read())
      .cells.flat()
      .map((cell) => cell.error ?? cell.value)
  const original = answers.map(rounded)
  const changed = [
    '#NUM!',
    -2060.1109115775994 + 36638 / 1.2233,
    69860.55776110795 - 93 / 1.01 ** 15,
    -565.3937965141264 * 1.0898,
  ].map(rounded)
  done(book.recalculate(true))
  const row = read()
  expect(row.map(rounded)).toEqual(original)
  const growth = 1 + Number(row[0])
  expect(-70427 + 20787 / growth + 18171 / growth ** 2 + 3904 / growth ** 3).toBeCloseTo(0, 7)
  done(done(book.range('Sheet1!A1:D1')).set([[70427, 0, 0, 0]]))
  expect(read().map(rounded)).toEqual(changed)
  done(book.undo())
  expect(read().map(rounded)).toEqual(original)
  done(book.redo())
  expect(read().map(rounded)).toEqual(changed)
  done(book.undo())
  expect(read().map(rounded)).toEqual(original)
}

it('N05 discovers cash flow functions and preserves Excel payment timing and returns through edits and XLSX [cap:SH-42] [cap:FN-IRR] [cap:FN-PMT] [cap:FN-PV] [cap:FN-NPV]', () => {
  const catalog = workbooks.formulas()
  for (const [name, syntax] of Object.entries({
    IRR: 'IRR(values, [number])',
    NPV: 'NPV(number, values...)',
    PV: 'PV(number, number, number, [number], [number])',
    PMT: 'PMT(number, number, number, [number], [number])',
  })) {
    expect(catalog.find((item) => item.name === name)).toMatchObject({ kind: 'function', syntax, returns: 'one' })
  }
  const book = workbooks.create('Cash flows', host())
  try {
    done(
      book.edit([
        {
          edit: 'setCells',
          at: 'Sheet1!A1',
          values: [
            [-70427, -36638, -93, 5, ...formulas.map((text) => '=' + text)],
            [20787, 6332],
            [18171, 29912],
            [3904, 16390],
          ],
        },
      ]),
    )
    checkChanges(book)
    const file = done(book.exportOffice())
    checkCaches(file.bytes)
    const restored = workbooks.open(done(book.save()), host())
    try {
      checkChanges(restored)
    } finally {
      restored.dispose()
    }
    const imported = done(workbooks.importOffice(file.bytes, 'Cash flows.xlsx', host()))
    try {
      checkChanges(imported)
    } finally {
      imported.dispose()
    }
  } finally {
    book.dispose()
  }
})
