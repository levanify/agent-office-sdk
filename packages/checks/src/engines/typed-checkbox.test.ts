import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { unpackFiles } from '@office/ooxml'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'

const host = () => {
  const context = shelfContext()
  return { context: () => context }
}
function done<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw Error(result.message)
  return result
}
type Book = ReturnType<typeof workbooks.create>
const cells = (book: Book, place: string) => done(done(book.range(place)).read()).cells
const total = (book: Book) => cells(book, 'Sheet1!B1')[0]?.[0]?.value
const on = (book: Book) => cells(book, 'Sheet1!A1:A4').map((line) => line[0]?.checkbox?.on)
const xml = (book: Book) =>
  new TextDecoder().decode(unpackFiles(done(book.exportOffice()).bytes).get('xl/worksheets/sheet1.xml'))
const reopened = (book: Book) =>
  done(workbooks.importOffice(done(book.exportOffice()).bytes, 'Typed checkbox.xlsx', host()))
const range = 'Sheet1!A1:A4'

it('S25 stores number checkbox values, totals them after each toggle and keeps their type after undo and reopening [cap:SH-25] [cap:CMD-SPREADSHEET-SET-INPUT-RULE]', () => {
  const book = workbooks.create('Numbers', host())
  try {
    done(
      book.edit([
        { edit: 'setCells', at: 'Sheet1!A1', values: [[2.5, '=SUM(A1:A4)'], [0], [{ kind: 'text', text: '2.5' }]] },
        { edit: 'setInputRule', range, rule: { allow: 'checkbox', checked: 2.5, unchecked: 0 } },
      ]),
    )
    expect(cells(book, 'Sheet1!A2')[0]?.[0]?.checkbox).toEqual({ checked: 2.5, unchecked: 0, on: false })
    expect(on(book)).toEqual([true, false, false, false])
    expect(xml(book)).toContain('2.5,0')
    const copy = reopened(book)
    try {
      for (const file of [book, copy]) {
        expect(cells(file, 'Sheet1!A1')[0]?.[0]?.checkbox).toEqual({ checked: 2.5, unchecked: 0, on: true })
        done(file.edit([{ edit: 'setCells', at: 'Sheet1!A2', validate: true, values: [[2.5]] }]))
        expect(total(file)).toBe(5)
        expect(on(file)).toEqual([true, true, false, false])
        done(file.undo())
        expect(total(file)).toBe(2.5)
        done(file.redo())
        expect(total(file)).toBe(5)
        done(file.undo())
        for (const value of [{ kind: 'text', text: '2.5' } as const, 1, true, 'Yes'])
          expect(file.edit([{ edit: 'setCells', at: 'Sheet1!A4', validate: true, values: [[value]] }])).toHaveProperty(
            'refused',
            'invalid',
          )
      }
    } finally {
      copy.dispose()
    }
  } finally {
    book.dispose()
  }
})

it('S25 stores logical and mixed checkbox pairs and still reads earlier text pairs as text [cap:SH-25] [cap:CMD-SPREADSHEET-SET-INPUT-RULE]', () => {
  const book = workbooks.create('Logical', host())
  try {
    const formula = '=COUNTIF(A1:A4,TRUE)'
    done(
      book.edit([
        { edit: 'setCells', at: 'Sheet1!A1', values: [[true, formula], ['Not yet']] },
        { edit: 'setInputRule', range, rule: { allow: 'checkbox', checked: true, unchecked: 'Not yet' } },
        { edit: 'setInputRule', range: 'Sheet1!C1:C2', rule: { allow: 'checkbox', checked: '1', unchecked: '0' } },
        { edit: 'setCells', at: 'Sheet1!C1', values: [[{ kind: 'text', text: '1' }]] },
      ]),
    )
    const copy = reopened(book),
      again = reopened(copy)
    try {
      for (const file of [book, copy, again]) {
        expect(cells(file, 'Sheet1!A1')[0]?.[0]?.checkbox).toEqual({ checked: true, unchecked: 'Not yet', on: true })
        expect(cells(file, 'Sheet1!C1')[0]?.[0]?.checkbox).toEqual({ checked: '1', unchecked: '0', on: true })
        done(file.edit([{ edit: 'setCells', at: 'Sheet1!A2', validate: true, values: [[true], ['not yet']] }]))
        expect(total(file)).toBe(2)
        expect(on(file)).toEqual([true, true, false, false])
        expect(
          file.edit([
            { edit: 'setCells', at: 'Sheet1!A4', validate: true, values: [[{ kind: 'text', text: 'TRUE' }]] },
          ]),
        ).toHaveProperty('refused', 'invalid')
      }
    } finally {
      copy.dispose()
      again.dispose()
    }
  } finally {
    book.dispose()
  }
})

it('S25 refuses a checkbox pair that shows the same value for two types and leaves the earlier rule [cap:SH-25] [cap:CMD-SPREADSHEET-SET-INPUT-RULE]', () => {
  const book = workbooks.create('Same', host())
  try {
    done(book.edit([{ edit: 'setInputRule', range, rule: { allow: 'checkbox', checked: 1, unchecked: 0 } }]))
    const before = xml(book)
    for (const [checked, unchecked] of [
      [1, '1'],
      [true, 'true'],
      [3, 3],
      [false, false],
    ] as const) {
      const refused = book.edit([{ edit: 'setInputRule', range, rule: { allow: 'checkbox', checked, unchecked } }])
      expect(refused).toMatchObject({ refused: 'invalid' })
      expect(isRefusal(refused) && refused.message).toContain('two distinct')
    }
    expect(xml(book)).toBe(before)
  } finally {
    book.dispose()
  }
})
