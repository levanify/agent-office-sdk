import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { unpackFiles } from '@office/ooxml'
import { workbooks, type WorkbookEdit } from '@office/sheet'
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
const parts = (book: Book) => {
  const decoder = new TextDecoder()
  return Object.fromEntries(
    [...unpackFiles(done(book.exportOffice()).bytes)].map(([name, bytes]) => [name, decoder.decode(bytes)]),
  )
}
const cells = (book: Book, place: string) => done(done(book.range(place)).read()).cells
const whole = (book: Book) => ({
  parts: parts(book),
  orders: cells(book, 'Sheet1!A1:F8'),
  summary: cells(book, 'Summary!A1:B3'),
  revision: book.revision,
})

it('S25 leaves the workbook, dependent sheets, rules and history unchanged after every kind of earlier edit in a refused batch [cap:SH-24] [cap:CMD-SPREADSHEET-SET-INPUT-RULE]', () => {
  const book = workbooks.create('Orders', host())
  try {
    done(
      book.edit([
        {
          edit: 'setCells',
          at: 'Sheet1!A1',
          values: [
            ['Limit', 'Amount', 'Left'],
            [10, 4, '=A2-B2'],
            [20, 5, '=A3-B3'],
          ],
        },
        { edit: 'addSheet', name: 'Summary' },
        { edit: 'setCells', at: 'Summary!A1', values: [['=SUM(Sheet1!B2:B9)', '=SUM(Sheet1!C2:C9)']] },
        {
          edit: 'setInputRule',
          range: 'Sheet1!B2:B9',
          rule: { allow: 'formula', formula: '=B2<=A2' },
        },
      ]),
    )
    done(book.edit([{ edit: 'setCells', at: 'Sheet1!B3', values: [[6]] }]))
    done(book.edit([{ edit: 'setCells', at: 'Sheet1!B2', values: [[7]] }]))
    done(book.undo())
    const before = whole(book)
    expect(before.summary[0]?.map((cell) => cell.value)).toEqual([10, 20])
    const paste: WorkbookEdit = {
      edit: 'setCells',
      at: 'Sheet1!A4',
      validate: true,
      values: [
        [3, 2],
        [3, 8],
        [3, 9],
      ],
    }
    const earlier: readonly WorkbookEdit[] = [
      { edit: 'setCells', at: 'Sheet1!A2', values: [[99]] },
      { edit: 'setCells', at: 'Sheet1!E2', values: [['=Summary!A1*2']] },
      { edit: 'clearCells', range: 'Sheet1!B3', what: 'content' },
      { edit: 'setInputRule', range: 'Sheet1!A4:A6', rule: { allow: 'wholeNumber', is: 'greaterThan', value: 1 } },
      { edit: 'insertRows', before: 'Summary!1:1', count: 1 },
      { edit: 'renameSheet', sheet: 'Summary', name: 'Totals' },
      { edit: 'setStyle', range: 'Sheet1!A1:C1', font: { bold: true } },
    ]
    for (const edits of [...earlier.map((edit) => [edit, paste]), [...earlier, paste], [paste, ...earlier]]) {
      const refused = book.edit(edits)
      expect(refused).toHaveProperty('refused', 'invalid')
      const message = isRefusal(refused) ? refused.message : ''
      expect(message).toContain('Sheet1!B5, Sheet1!B6.')
      expect(message).not.toContain('Sheet1!B4')
      expect(whole(book)).toEqual(before)
    }
    done(book.redo())
    expect(cells(book, 'Summary!A1:B1')[0]?.map((cell) => cell.value)).toEqual([13, 17])
    done(book.undo())
    done(
      book.edit([
        ...earlier.slice(0, 2),
        {
          ...paste,
          values: [
            [3, 2],
            [3, 1],
          ],
        },
      ]),
    )
    expect(cells(book, 'Summary!A1:B1')[0]?.map((cell) => cell.value)).toEqual([13, 109])
    expect(cells(book, 'Sheet1!E2')[0]?.[0]?.value).toBe(26)
    done(book.undo())
    expect({ ...whole(book), revision: 0 }).toEqual({ ...before, revision: 0 })
  } finally {
    book.dispose()
  }
})

it('S25 judges a batch against the rule that the same batch adds and rolls that rule back too [cap:SH-24] [cap:CMD-SPREADSHEET-SET-INPUT-RULE]', () => {
  const book = workbooks.create('New rule', host())
  try {
    done(
      book.edit([
        { edit: 'addSheet', name: 'Lists' },
        { edit: 'setCells', at: 'Lists!A1', values: [['Open'], ['Closed']] },
        { edit: 'setCells', at: 'Sheet1!B1', values: [['=COUNTIF(A1:A5,"Open")']] },
      ]),
    )
    const before = parts(book)
    const rule = {
      edit: 'setInputRule',
      range: 'Sheet1!A1:A5',
      rule: { allow: 'list', from: 'Lists!A1:A2' },
    } satisfies WorkbookEdit
    const swap = { edit: 'setCells', at: 'Lists!A2', values: [['Waiting']] } satisfies WorkbookEdit
    const write = (second: string) =>
      ({ edit: 'setCells', at: 'Sheet1!A1', validate: true, values: [['Open'], [second]] }) satisfies WorkbookEdit
    const refused = book.edit([rule, swap, write('Closed')])
    expect(refused).toMatchObject({ refused: 'invalid' })
    expect(isRefusal(refused) && refused.message).toContain('Sheet1!A2')
    expect(parts(book)).toEqual(before)
    done(book.edit([rule, swap, write('Waiting')]))
    expect(cells(book, 'Sheet1!A1:B2').map((line) => line[0]?.value)).toEqual(['Open', 'Waiting'])
    expect(cells(book, 'Sheet1!B1')[0]?.[0]?.value).toBe(1)
    done(book.undo())
    expect(parts(book)).toEqual(before)
  } finally {
    book.dispose()
  }
})
