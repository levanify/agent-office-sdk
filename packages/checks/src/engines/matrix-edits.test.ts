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
const cells = (book: Book, at: string) => done(done(book.range('Sheet1!' + at)).read()).cells
const values = (book: Book, at: string) => cells(book, at).map((row) => row.map((c) => c.error ?? c.value ?? null))

it('N05 repeats seed zero after the last supported seed through a workbook command and undo [cap:SH-40] [cap:CMD-SPREADSHEET-RECALCULATE]', () => {
  const book = workbooks.create('Draws', host())
  try {
    const seed = (n: number) => book.edit([{ edit: 'setCalculation', seed: n }])
    done(seed(0))
    done(
      book.edit([
        {
          edit: 'setCells',
          at: 'Sheet1!A1',
          values: [['=RANDARRAY(2,3,-10,40,TRUE)', null, null, null, '=RANDARRAY(3,2)']],
        },
      ]),
    )
    const read = () => values(book, 'A1:F3')
    const zero = read()
    done(seed(4294967295))
    const last = read()
    expect(last).not.toEqual(zero)
    const revision = book.revision
    expect(seed(4294967296)).toHaveProperty('refused', 'invalid')
    expect(seed(-1)).toHaveProperty('refused', 'invalid')
    expect(book.revision).toBe(revision)
    done(book.recalculate(false))
    expect(read()).toEqual(last)
    done(book.recalculate(true))
    expect(read()).toEqual(zero)
    done(book.undo())
    expect(read()).toEqual(last)
    done(book.redo())
    expect(read()).toEqual(zero)
    const saved = workbooks.open(done(book.save()), host())
    try {
      expect(values(saved, 'A1:F3')).toEqual(zero)
    } finally {
      saved.dispose()
    }
    const imported = done(workbooks.importOffice(done(book.exportOffice()).bytes, 'Draws.xlsx', host()))
    try {
      expect(values(imported, 'A1:F3')).toEqual(zero)
      done(
        imported.edit([
          { edit: 'setCalculation', seed: 4294967295 },
          { edit: 'recalculate', random: true },
        ]),
      )
      expect(values(imported, 'A1:F3')).toEqual(zero)
    } finally {
      imported.dispose()
    }
  } finally {
    book.dispose()
  }
})

const fixed = { edit: 'setArrayFormula' as const, range: 'Sheet1!C1:D2', formula: '=A1:B2*2' }
function replace(book: Book) {
  const before = book.revision
  const read = () => values(book, 'C1:D2')
  const region = { range: 'C1:D2', origin: 'C1' }
  expect(read()).toEqual([
    [2, 4],
    [6, 8],
  ])
  for (const cell of cells(book, 'C1:D2').flat()) expect(cell).toHaveProperty('fixedArray', region)
  for (const cell of cells(book, 'F1:G2').flat()) expect(cell).not.toHaveProperty('fixedArray')
  expect(book.edit([{ ...fixed, range: 'Sheet1!D1:D2' }])).toHaveProperty('refused', 'part_of_array')
  expect(book.edit([{ edit: 'setCells', at: 'Sheet1!C2', values: [[99]] }])).toHaveProperty('refused', 'part_of_array')
  expect(book.revision).toBe(before)
  done(book.edit([{ ...fixed, formula: '=A1:B2*3' }]))
  expect(read()).toEqual([
    [3, 6],
    [9, 12],
  ])
  expect(book.editAt(before, [fixed])).toHaveProperty('refused', 'changed_since')
  done(book.undo())
  expect(read()).toEqual([
    [2, 4],
    [6, 8],
  ])
  done(book.redo())
  expect(read()).toEqual([
    [3, 6],
    [9, 12],
  ])
}

it('N05 S10 identifies the complete fixed region on every member and preserves its dimensions on replacement [cap:SH-41]', () => {
  const book = workbooks.create('Matrix', host())
  try {
    done(
      book.edit([
        {
          edit: 'setCells',
          at: 'Sheet1!A1',
          values: [
            [1, 2],
            [3, 4],
          ],
        },
        { edit: 'setCells', at: 'Sheet1!F1', values: [['=SEQUENCE(2,2)']] },
        fixed,
      ]),
    )
    const saved = done(book.save())
    const file = done(book.exportOffice()).bytes
    const pack = OfficePackage.open(file)
    expect(checkPackage(pack)).toEqual([])
    const sheet = pack.xml('xl/worksheets/sheet1.xml')
    if (!sheet) throw new Error('Missing array sheet')
    const anchor = [...everyElement(sheet)].find((e) => e.name === 'c' && attribute(e, 'r') === 'C1')
    const formula = child(anchor, 'f')
    expect([attribute(formula, 't'), attribute(formula, 'ref'), textOf(formula)]).toEqual(['array', 'C1:D2', 'A1:B2*2'])
    replace(book)
    const snapshot = workbooks.open(saved, host())
    try {
      replace(snapshot)
    } finally {
      snapshot.dispose()
    }
    const imported = done(workbooks.importOffice(file, 'Matrix.xlsx', host()))
    try {
      replace(imported)
    } finally {
      imported.dispose()
    }
  } finally {
    book.dispose()
  }
})
