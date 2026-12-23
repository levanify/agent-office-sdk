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
const functions = ['SUM', 'AVERAGE', 'COUNT']
const totals = (args: string) => functions.map((name) => '=' + name + '(' + args + ')')
const expected = [
  [3, 1.5, 2],
  [7, 1.75, 4],
  [3, 1.5, 2],
  [0, '#DIV/0!', 0],
  ['#VALUE!', '#VALUE!', 1],
]

function inspect(bytes: Uint8Array) {
  const pack = OfficePackage.open(bytes)
  expect(checkPackage(pack)).toEqual([])
  const sheet = pack.xml('xl/worksheets/sheet1.xml')
  if (!sheet) throw new Error('Missing totals sheet')
  const nodes = [...everyElement(sheet)]
  const row = nodes.find((e) => e.name === 'row' && attribute(e, 'r') === '2')
  expect(attribute(row, 'hidden')).toBe('1')
  const cells = nodes.filter((e) => e.name === 'c' && child(e, 'f') !== undefined)
  expect(cells.map((e) => textOf(child(e, 'v')))).toEqual(expected.flat().map(String))
}

function editHiddenPayment(book: Book) {
  const output = done(book.range('Sheet1!B1:D5'))
  const read = () => done(output.read()).cells.map((row) => row.map((cell) => cell.error ?? cell.value))
  done(book.recalculate(true))
  expect(read()).toEqual(expected)
  const before = book.revision
  const replace = (at: number) => book.editAt(at, [{ edit: 'setCells', at: 'Sheet1!A2', values: [['=1/0']] }])
  done(replace(before))
  expect(read()).toEqual([['#DIV/0!', '#DIV/0!', 1], ...expected.slice(1)])
  expect(replace(before)).toHaveProperty('refused', 'changed_since')
  expect(book.editAt(before, [{ edit: 'setCells', at: 'Sheet1!A2', values: [[20]] }])).toHaveProperty(
    'refused',
    'changed_since',
  )
  expect(book.revision).toBe(before + 1)
  done(book.undo())
  expect(read()).toEqual(expected)
  done(book.redo())
  expect(read()).toEqual([['#DIV/0!', '#DIV/0!', 1], ...expected.slice(1)])
  done(book.undo())
  expect(read()).toEqual(expected)
}

it('N05 discovers totals and distinguishes direct inputs, arrays and hidden rows under replay [cap:SH-31] [cap:FN-SUM] [cap:FN-AVERAGE] [cap:FN-COUNT]', () => {
  const catalog = workbooks.formulas()
  for (const name of functions)
    expect(catalog.find((item) => item.name === name)).toMatchObject({
      syntax: name + '(values...)',
      minimum: 1,
      errors: name === 'COUNT' ? 'swallowed' : 'passed',
    })
  const book = workbooks.create('Totals', host())
  try {
    done(
      book.edit([
        { edit: 'setCells', at: 'Sheet1!A1', values: [[1], [2], [{ kind: 'text', text: '3' }], [true], [null]] },
        { edit: 'setHidden', rows: 'Sheet1!2:2', hidden: true },
        {
          edit: 'setCells',
          at: 'Sheet1!B1',
          values: [totals('A1:A5'), totals('1,2,"3",TRUE'), totals('{1,2,"3",TRUE}'), totals('E1:E5'), totals('1,"x"')],
        },
      ]),
    )
    editHiddenPayment(book)
    const bytes = done(book.exportOffice()).bytes
    inspect(bytes)
    const saved = workbooks.open(done(book.save()), host())
    try {
      editHiddenPayment(saved)
    } finally {
      saved.dispose()
    }
    const imported = done(workbooks.importOffice(bytes, 'Totals.xlsx', host()))
    try {
      editHiddenPayment(imported)
    } finally {
      imported.dispose()
    }
  } finally {
    book.dispose()
  }
})
