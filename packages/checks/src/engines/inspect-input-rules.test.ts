import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'
import { Schema } from 'effect'

const host = () => {
  const context = shelfContext()
  return { context: () => context }
}
function done<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw Error(result.message)
  return result
}
type Book = ReturnType<typeof workbooks.create>
const rules = 'Sheet1!@rules'
const details = (text: string | undefined) =>
  Schema.decodeUnknownSync(Schema.Record(Schema.String, Schema.Unknown))(JSON.parse(text ?? '{}'))
const listed = (book: Book) =>
  done(book.objects(rules)).objects.map(({ kind, id, place, text }) => ({ kind, id, place, ...details(text) }))
const at = (book: Book, cell: string) => details(done(book.objects(rules + ':' + cell)).objects[0]?.text)

it('S25 lists numbered rules with regions, severity, prompts and formulas that setInputRule can address [cap:SH-24] [cap:CMD-SPREADSHEET-SET-INPUT-RULE]', () => {
  const book = workbooks.create('Rules', host())
  try {
    done(
      book.edit([
        {
          edit: 'setInputRule',
          range: 'Sheet1!B2:B8',
          rule: { allow: 'wholeNumber', is: 'between', value: 1, and: '=$D$1*2' },
          blankAllowed: false,
          help: { title: 'Units', text: 'Whole boxes' },
          whenWrong: { do: 'warn', title: 'Too many', text: 'Check the stock' },
        },
        {
          edit: 'setInputRule',
          range: 'Sheet1!B4:B5',
          rule: { allow: 'list', from: ['Red', 'Blue'], dropdown: false },
        },
        {
          edit: 'setInputRule',
          range: 'Sheet1!C2:C8',
          rule: { allow: 'formula', formula: '=C2>B2' },
          whenWrong: { do: 'nothing' },
        },
      ]),
    )
    const [first, second, third, ...more] = listed(book)
    expect(more).toEqual([])
    expect(first).toMatchObject({
      kind: 'inputRule',
      place: 'Sheet1!B2:B3',
      number: 1,
      areas: ['Sheet1!B2:B3', 'Sheet1!B6:B8'],
      allow: 'wholeNumber',
      is: 'between',
      formulas: ['1', '$D$1*2'],
      blankAllowed: false,
      help: { title: 'Units', text: 'Whole boxes', shown: true },
      whenWrong: { do: 'warn', title: 'Too many', text: 'Check the stock' },
    })
    expect(second).toMatchObject({
      number: 2,
      allow: 'list',
      formulas: ['"Red,Blue"'],
      dropdown: false,
      blankAllowed: true,
    })
    expect(second).not.toHaveProperty('is')
    expect(third).toMatchObject({ number: 3, allow: 'formula', formulas: ['C2>B2'], whenWrong: { do: 'nothing' } })
    const page = done(book.objects(rules, { limit: 2 }))
    expect(page.objects.map((item) => item.id)).toEqual([first?.id, second?.id])
    expect(done(book.objects(rules, { limit: 2, after: page.next ?? '' })).objects.map((item) => item.id)).toEqual([
      third?.id,
    ])
    done(book.edit([{ edit: 'setInputRule', only: { sheet: 'Sheet1', rule: 2 }, rule: null }]))
    expect(listed(book).map((item) => item.id)).toEqual([first?.id, third?.id])
    done(book.edit([{ edit: 'renameSheet', sheet: 'Sheet1', name: 'Stock 2026' }]))
    expect(done(book.objects("'Stock 2026'!@rules")).objects[0]?.place).toBe("'Stock 2026'!B2:B3")
  } finally {
    book.dispose()
  }
})

it('S25 resolves bounds, choices on another sheet, checkbox values and the state of the present content for one cell [cap:SH-24] [cap:SH-25] [cap:CMD-SPREADSHEET-SET-INPUT-RULE]', () => {
  const book = workbooks.create('Cell', host())
  try {
    done(
      book.edit([
        { edit: 'addSheet', name: 'Lists' },
        { edit: 'setCells', at: 'Lists!A1', values: [['Open'], ['Closed'], ['']] },
        { edit: 'setCells', at: 'Sheet1!A1', values: [[4], [6]] },
        {
          edit: 'setCells',
          at: 'Sheet1!B1',
          values: [
            [9, 'Open', 'Done'],
            [9, 'Later', 'Else'],
          ],
        },
        {
          edit: 'setInputRule',
          range: 'Sheet1!B1:B3',
          rule: { allow: 'number', is: 'between', value: 1, and: '=A1*2' },
        },
        { edit: 'setInputRule', range: 'Sheet1!C1:C3', rule: { allow: 'list', from: 'Lists!A1:A3' } },
        {
          edit: 'setInputRule',
          range: 'Sheet1!D1:D3',
          rule: { allow: 'checkbox', checked: 'Done', unchecked: 'Waiting' },
        },
      ]),
    )
    expect(at(book, 'B1')).toMatchObject({ number: 1, bounds: [1, 8], formulas: ['1', 'A1*2'], state: 'breaks' })
    expect(at(book, 'B2')).toMatchObject({ bounds: [1, 12], formulas: ['1', 'A2*2'], state: 'fits' })
    expect(at(book, 'B3')).toMatchObject({ state: 'blank', takes: 'a number between 1 and A3*2' })
    expect(at(book, 'C1')).toMatchObject({ choices: ['Open', 'Closed'], choicesComplete: true, state: 'fits' })
    expect(at(book, 'C2')).toMatchObject({ state: 'breaks' })
    expect(at(book, 'D1')).toMatchObject({
      allow: 'checkbox',
      checkbox: { checked: 'Done', unchecked: 'Waiting' },
      state: 'fits',
    })
    expect(at(book, 'D2')).toMatchObject({ state: 'breaks' })
    done(
      book.edit([
        { edit: 'setCells', at: 'Lists!A2', values: [['Later']] },
        { edit: 'setCells', at: 'Sheet1!A1', values: [[5]] },
      ]),
    )
    expect(at(book, 'C2')).toMatchObject({ choices: ['Open', 'Later'], state: 'fits' })
    expect(at(book, 'B1')).toMatchObject({ bounds: [1, 10], state: 'fits' })
    expect(done(book.objects(rules + ':E1')).objects).toEqual([])
    done(
      book.edit([
        { edit: 'setCells', at: 'Lists!B1', values: Array.from({ length: 150 }, (_, n) => ['Item ' + n]) },
        { edit: 'setInputRule', range: 'Sheet1!E1', rule: { allow: 'list', from: 'Lists!B1:B150' } },
      ]),
    )
    const long = Schema.decodeUnknownSync(
      Schema.Struct({ choices: Schema.Array(Schema.String), choicesComplete: Schema.Boolean }),
    )(at(book, 'E1'))
    expect([long.choices.length, long.choices.at(-1), long.choicesComplete]).toEqual([100, 'Item 99', false])
  } finally {
    book.dispose()
  }
})

it('S25 refuses malformed rule addresses and incompatible previews without affecting ordinary cell reads [cap:SH-24] [cap:CMD-SPREADSHEET-SET-INPUT-RULE]', () => {
  const book = workbooks.create('Addresses', host())
  try {
    expect(done(book.objects(rules)).objects).toEqual([])
    for (const suffix of [':B2:B4', ':B0', ':', ':1', ':B2!D2', 's'])
      expect(isRefusal(book.objects(rules + suffix)), suffix).toBe(true)
    expect(book.objects('Missing!@rules')).toHaveProperty('refused')
    expect(book.objects(rules, { find: { text: 'a', inside: 'value' } })).toHaveProperty('refused', 'invalid')
    expect(book.objects(rules, { split: { delimiter: ',' } })).toHaveProperty('refused', 'invalid')
    expect(book.objects(rules, { after: '7' })).toHaveProperty('refused', 'invalid')
    expect(book.objects(rules, { limit: 0 })).toHaveProperty('refused', 'invalid')
    expect(done(book.objects('Sheet1!A1')).objects[0]?.kind).toBe('cell')
  } finally {
    book.dispose()
  }
})
