import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { unpackFiles } from '@office/ooxml'
import { workbooks, type WorkbookEdit } from '@office/sheet'
import { expect, it } from 'vitest'

function accepted<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw Error(result.message)
  return result
}
type Book = ReturnType<typeof workbooks.create>
function client() {
  const context = shelfContext()
  return { context: () => context }
}
function values(book: Book, at: string) {
  return accepted(accepted(book.range(at)).read()).cells.map((row) =>
    row.map((cell) => (cell.state === 'empty' ? null : cell.value)),
  )
}
function xml(book: Book) {
  return new TextDecoder().decode(unpackFiles(accepted(book.exportOffice()).bytes).get('xl/worksheets/sheet1.xml'))
}

it('S12 keeps a hyperlink on the unsorted column and follows the linked record inside the selection [cap:SH-19] [cap:CMD-SPREADSHEET-SORT]', () => {
  const host = client(),
    book = workbooks.create('Shipping', host)
  try {
    accepted(
      book.edit([
        {
          edit: 'setCells',
          at: 'Sheet1!A1',
          values: [
            ['Area', 'Record', 'Team', 'Rank', 'Cost', 10],
            ['North', 'late', 'Q', 2, '=D2*$F$1'],
            ['West', 'first', 'B', 1, '=D3*$F$1'],
            ['East', 'hidden', 'A', 7, '=D4*$F$1'],
            ['South', 'next', 'B', 1, '=D5*$F$1'],
            ['West', 'last', 'B', null, '=D6*$F$1'],
            ['East', 'third', 'B', 5, '=D7*$F$1'],
          ],
        },
        { edit: 'setHidden', rows: 'Sheet1!4:4', hidden: true },
        { edit: 'setNote', cell: 'Sheet1!B2', text: 'Freight' },
        { edit: 'setHyperlink', at: 'Sheet1!A2:B2', to: 'https://example.org/freight' },
      ]),
    )
    const before = values(book, 'Sheet1!A1:E7')
    const ask = {
      edit: 'sort',
      range: 'Sheet1!B1:E7',
      by: [{ column: 'Team' }, { column: 'Rank', descending: true }],
    } satisfies WorkbookEdit
    const refs = (file: Book) =>
      [...xml(file).matchAll(/<hyperlink\b[^>]*\bref="([^"]+)"/g)]
        .map((m) => m[1])
        .sort((a, b) => (a === b ? 0 : (a ?? '') < (b ?? '') ? -1 : 1))
    expect(refs(book)).toEqual(['A2:B2'])
    expect(book.edit([ask, { ...ask, by: [{ column: 'missing' }] }])).toMatchObject({ refused: 'invalid' })
    expect(values(book, 'Sheet1!A1:E7')).toEqual(before)
    accepted(book.edit([ask]))
    const check = (file: Book) => {
      expect(values(file, 'Sheet1!A1:E7')).toEqual([
        ['Area', 'Record', 'Team', 'Rank', 'Cost'],
        ['North', 'third', 'B', 5, 50],
        ['West', 'first', 'B', 1, 10],
        ['East', 'hidden', 'A', 7, 70],
        ['South', 'next', 'B', 1, 10],
        ['West', 'last', 'B', null, 0],
        ['East', 'late', 'Q', 2, 20],
      ])
      expect(accepted(file.objects('Sheet1!B7')).objects[0]?.cell?.note).toBe('Freight')
      expect(refs(file)).toEqual(['A2', 'B7'])
    }
    check(book)
    accepted(book.undo())
    expect(refs(book)).toEqual(['A2:B2'])
    expect(values(book, 'Sheet1!A1:E7')).toEqual(before)
    accepted(book.redo())
    check(book)
    const again = accepted(workbooks.importOffice(accepted(book.exportOffice()).bytes, 'Order.xlsx', host))
    try {
      check(again)
    } finally {
      again.dispose()
    }
  } finally {
    book.dispose()
  }
})

it('S12 snapshots conditional fills and fonts before sorting a palette with repeated and unknown colours [cap:SH-23] [cap:CMD-SPREADSHEET-SORT]', () => {
  const book = workbooks.create('Class', client()),
    range = 'Sheet1!A1:B7'
  try {
    accepted(
      book.edit([
        {
          edit: 'setCells',
          at: 'Sheet1!A1',
          values: [
            ['Name', 'Score'],
            ['pen', 2],
            ['ink', 10],
            ['pad', 5],
            ['bag', 10],
            ['clip', 2],
            ['paper', 6],
          ],
        },
        { edit: 'setStyle', range: 'Sheet1!A2:A7', fill: '#FF2222' },
        {
          edit: 'setConditionalFormats',
          range: 'Sheet1!A2:A7',
          rules: [
            { when: 'formula', formula: '=$B2>=10', look: { fill: '#11AA22', colour: '#3311EE' }, stop: true },
            { when: 'formula', formula: '=$B2>=5', look: { fill: '#DDAA33', colour: '#332211' } },
          ],
        },
      ]),
    )
    const names = () => values(book, 'Sheet1!A2:A7').flat()
    const palette = {
      edit: 'sort',
      range,
      by: [
        { column: 'Name', fill: '#11aa22' },
        { column: 'Name', fill: '#ddaa33' },
      ],
    } satisfies WorkbookEdit
    const order = ['ink', 'bag', 'pad', 'paper', 'pen', 'clip']
    accepted(book.edit([palette]))
    expect(names()).toEqual(order)
    accepted(book.undo())
    expect(names()).toEqual(['pen', 'ink', 'pad', 'bag', 'clip', 'paper'])
    accepted(book.redo())
    expect(names()).toEqual(order)
    accepted(
      book.edit([
        { edit: 'setCells', at: 'Sheet1!B5', values: [[12]] },
        { edit: 'sort', range, by: [{ column: 'Name', font: '#3311ee', descending: true }] },
      ]),
    )
    expect(names()).toEqual(['pad', 'pen', 'clip', 'ink', 'bag', 'paper'])
    accepted(book.edit([palette]))
    expect(names()).toEqual(['ink', 'bag', 'paper', 'pad', 'pen', 'clip'])
  } finally {
    book.dispose()
  }
})
