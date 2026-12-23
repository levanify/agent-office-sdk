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
const read = (book: Book, place: string) =>
  done(done(book.range(place)).read()).cells.map((line) => line.map((cell) => cell.value ?? null))
const xml = (book: Book) =>
  new TextDecoder().decode(unpackFiles(done(book.exportOffice()).bytes).get('xl/worksheets/sheet1.xml'))
it('S25 evaluates stop formulas against new limits in previously empty rows, restoring earlier batch writes on failure [cap:SH-24] [cap:CMD-SPREADSHEET-SET-INPUT-RULE]', () => {
  const book = workbooks.create('Limits', host())
  try {
    const at = 'Sheet1!A2'
    done(
      book.edit([
        { edit: 'setCells', at: 'Sheet1!C2', values: [['=A2+B2'], ['=A3+B3']] },
        {
          edit: 'setInputRule',
          range: 'Sheet1!B2:B3',
          rule: { allow: 'formula', formula: '=B2>A2' },
          whenWrong: { do: 'stop', text: 'Above limit' },
        },
      ]),
    )
    const before = read(book, 'Sheet1!A2:D3')
    const wrong = book.edit([
      { edit: 'setCells', at: 'Sheet1!D2', values: [[1]] },
      {
        edit: 'setCells',
        at,
        validate: true,
        values: [
          [7, 3],
          [8, 2],
        ],
      },
    ])
    expect(wrong).toHaveProperty('refused', 'invalid')
    expect(isRefusal(wrong) && wrong.message).toMatch(/Sheet1!B2.*Sheet1!B3/)
    expect(read(book, 'Sheet1!A2:D3')).toEqual(before)
    done(
      book.edit([
        {
          edit: 'setCells',
          at,
          validate: true,
          values: [
            [7, 9],
            [8, 20],
          ],
        },
      ]),
    )
    expect(read(book, 'Sheet1!A2:C3')).toEqual([
      [7, 9, 16],
      [8, 20, 28],
    ])
    done(book.undo())
    expect(read(book, 'Sheet1!A2:D3')).toEqual(before)
  } finally {
    book.dispose()
  }
})
it('S25 refuses yesterday’s dropdown choice when the same paste replaces the list and restores the source on undo [cap:SH-24] [cap:CMD-SPREADSHEET-SET-INPUT-RULE]', () => {
  const book = workbooks.create('Options', host())
  try {
    const at = 'Sheet1!A1'
    done(
      book.edit([
        {
          edit: 'setCells',
          at,
          values: [
            ['West', 'West'],
            ['East', 'East'],
          ],
        },
        {
          edit: 'setInputRule',
          range: 'Sheet1!B1:B2',
          blankAllowed: false,
          rule: { allow: 'list', from: 'Sheet1!A1:A2' },
        },
      ]),
    )
    expect(book.edit([{ edit: 'setCells', at, validate: true, values: [['North', 'West']] }])).toHaveProperty(
      'refused',
      'invalid',
    )
    expect(read(book, 'Sheet1!A1:B2')).toEqual([
      ['West', 'West'],
      ['East', 'East'],
    ])
    done(book.edit([{ edit: 'setCells', at, validate: true, values: [['North', 'North']] }]))
    done(book.undo())
    expect(xml(book)).toContain('sqref="B1:B2"')
    expect(read(book, 'Sheet1!A1:B2')).toEqual([
      ['West', 'West'],
      ['East', 'East'],
    ])
    done(book.edit([{ edit: 'setCells', at: 'Sheet1!D1', values: [['North', 'West']] }]))
    expect(
      book.edit([{ edit: 'copyCells', from: 'Sheet1!D1:E1', to: at, what: 'values', validate: true }]),
    ).toHaveProperty('refused', 'invalid')
  } finally {
    book.dispose()
  }
})
it('S25 refuses ambiguous removal instead of clipping a second disjoint rule and reopens split regions [cap:SH-24] [cap:CMD-SPREADSHEET-SET-INPUT-RULE]', () => {
  const book = workbooks.create('Areas', host())
  try {
    const range = 'Sheet1!B4:B5'
    done(
      book.edit([
        { edit: 'setInputRule', range: 'Sheet1!B2:B8', rule: { allow: 'formula', formula: '=B2>A2' } },
        { edit: 'setInputRule', range, rule: { allow: 'list', from: ['Red', 'Blue'] } },
      ]),
    )
    const before = xml(book)
    expect(before).toContain('sqref="B2:B3 B6:B8"')
    expect(book.edit([{ edit: 'setInputRule', range, only: { sheet: 'Sheet1', rule: 1 }, rule: null }])).toHaveProperty(
      'refused',
      'invalid',
    )
    expect(xml(book)).toBe(before)
    const copy = done(workbooks.importOffice(done(book.exportOffice()).bytes, 'Areas.xlsx', host()))
    try {
      for (const file of [book, copy]) {
        done(file.edit([{ edit: 'setInputRule', only: { sheet: 'Sheet1', rule: 1 }, rule: null }]))
        expect(xml(file)).toContain('sqref="B4:B5"')
        done(file.undo())
        const result = file.edit([{ edit: 'setCells', validate: true, at: 'Sheet1!A6', values: [[7, 3]] }])
        expect(result).toHaveProperty('refused', 'invalid')
      }
    } finally {
      copy.dispose()
    }
  } finally {
    book.dispose()
  }
})
