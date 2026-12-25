import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'

const at = 'Report!A3',
  values = `This copy holds plain values instead of the pivot at ${at}. They cannot be refreshed.`,
  old = `The pivot at ${at} was not up to date, so these values can be old. Refresh it and make a new copy.`
function accepted<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
function sales(more: object = {}) {
  const context = shelfContext(),
    book = workbooks.create('Sales', { context: () => context })
  accepted(
    book.edit([
      { edit: 'addSheet', name: 'Report' },
      {
        edit: 'setCells',
        at: 'Sheet1!A1',
        values: [
          ['Team', 'Quarter', 'Sales'],
          ['North', 'Q1', 8],
          ['South', 'Q1', 5],
          ['North', 'Q2', 3],
        ],
      },
      { edit: 'setPivot', at, source: 'Sheet1!A1:C4', rows: 'Team', columns: 'Quarter', values: 'Sales', ...more },
    ]),
  )
  return book
}

function taken(book: ReturnType<typeof sales>, copy: 'full' | 'clean' | 'numbers') {
  return (accepted(book.exportOffice(copy)).notes ?? []).filter((note) => note.includes('pivot'))
}

it('S11 names the pivot that a clean or numbers copy holds as plain values and says when it was out of date [cap:SH-49]', () => {
  const book = sales()
  try {
    expect(taken(book, 'clean')).toEqual([values])
    expect(taken(book, 'numbers')).toEqual([values])
    expect(taken(book, 'full')).toEqual([])
    accepted(book.edit([{ edit: 'setCells', at: 'Sheet1!C2', values: [[80]] }]))
    expect(taken(book, 'clean')).toEqual([values, old])
    expect(taken(book, 'numbers')).toEqual([values, old])
  } finally {
    book.dispose()
  }
})
it('S11 names the pivot in XLS, XLSB, ODS and CSV copies of the sheet that holds it [cap:SH-49]', () => {
  const book = sales()
  try {
    for (const left of [
      book.exportOds(),
      book.exportXls(),
      book.exportXls('full', 'Report'),
      book.exportXlsb(),
      book.exportDelimited('csv', 'Report'),
    ])
      expect(accepted(left).notes).toContain(values)
    for (const left of [
      book.exportXls('full', 'Sheet1'),
      book.exportXlsb('full', 'Sheet1'),
      book.exportDelimited('csv', 'Sheet1'),
    ])
      expect(accepted(left).notes ?? []).not.toContain(values)
    accepted(book.edit([{ edit: 'setCells', at: 'Sheet1!C2', values: [[80]] }]))
    expect(accepted(book.exportDelimited('csv', 'Report')).notes).toEqual([values, old])
  } finally {
    book.dispose()
  }
})
it('S11 offers the clean copy when a pivot cannot stay a pivot in the full copy [cap:SH-49]', () => {
  const book = sales({ showAs: 'runningTotal' })
  try {
    expect(book.exportOffice('full')).toMatchObject({
      refused: 'unsupported',
      message: `Cannot save a native pivot at ${at}. Native filters and derived measures are not available. Choose a clean copy to keep its values and the other formulas, or a numbers-only copy to keep values only`,
    })
    accepted(book.edit([{ edit: 'setCells', at: 'Sheet1!C2', values: [[80]] }]))
    expect(book.exportOffice('full')).toMatchObject({
      refused: 'unconfirmed',
      message: `Refresh the pivot at ${at} with setPivot and only that "at", or remove it, before exporting, or choose a clean or numbers-only copy to keep the values it shows now`,
    })
  } finally {
    book.dispose()
  }
})
