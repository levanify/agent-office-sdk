import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { unpackFiles } from '@office/ooxml'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'
function accepted<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw Error(result.message)
  return result
}
const range = 'Sheet1!A1:C5'
function orders() {
  const context = shelfContext(),
    host = { context: () => context },
    book = workbooks.create('Stock', host)
  try {
    accepted(
      book.edit([
        {
          edit: 'setCells',
          at: 'Sheet1!A1',
          values: [
            ['Record', 'Units', 'Region', 'Parcel'],
            ['ink', 2, 'North', 'X'],
            ['pen', 9, 'East', 'Y'],
            ['desk', 1, 'West', 'Z'],
            ['pad', 9, 'South', 'V'],
          ],
        },
        { edit: 'setHyperlink', at: 'Sheet1!C2:D3', place: 'Sheet1!A1' },
        {
          edit: 'setConditionalFormats',
          range: 'Sheet1!B2:B5',
          rules: [
            {
              when: 'colourScale',
              stops: [
                { at: 'min', colour: '#AACC44' },
                { at: 'max', colour: '#990022' },
              ],
            },
          ],
        },
      ]),
    )
    return accepted(workbooks.importOffice(accepted(book.exportOffice()).bytes, 'Stock.xlsx', host))
  } finally {
    book.dispose()
  }
}
it('S12 splits the retained hyperlink over two columns when only the linked region follows the imported records [cap:SH-19] [cap:CMD-SPREADSHEET-SORT]', () => {
  const book = orders()
  try {
    const slots = () => {
      const xml = new TextDecoder().decode(
        unpackFiles(accepted(book.exportOffice()).bytes).get('xl/worksheets/sheet1.xml'),
      )
      const linked = new Set<string>()
      for (const m of xml.matchAll(/<hyperlink\b[^>]*\bref="([CD])(\d+)(?::([CD])(\d+))?"/g)) {
        for (let row = Number(m[2]); row <= Number(m[4] ?? m[2]); row++) {
          for (const col of m[3] === undefined || m[1] === m[3] ? [m[1]] : ['C', 'D']) linked.add(String(col) + row)
        }
      }
      return linked
    }
    const before = new Set(['C2', 'C3', 'D2', 'D3'])
    expect(slots()).toEqual(before)
    accepted(book.edit([{ edit: 'sort', range, by: [{ column: 'Units' }, { column: 'Region' }] }]))
    expect(accepted(accepted(book.range('Sheet1!C2:D5')).read()).cells.map((row) => row.map((c) => c.value))).toEqual([
      ['West', 'X'],
      ['North', 'Y'],
      ['East', 'Z'],
      ['South', 'V'],
    ])
    expect(slots()).toEqual(new Set(['C3', 'C4', 'D2', 'D3']))
    accepted(book.undo())
    expect(slots()).toEqual(before)
  } finally {
    book.dispose()
  }
})
it('S12 sorts by the highest displayed endpoint of an imported color scale and retains both ties [cap:SH-23] [cap:CMD-SPREADSHEET-SORT]', () => {
  const book = orders()
  try {
    const names = () =>
      accepted(accepted(book.range('Sheet1!A2:A5')).read()).cells.flatMap((row) => row.map((c) => c.value))
    expect(accepted(book.objects('Sheet1!@formats:B3')).objects[0]?.text).toContain('#990022')
    accepted(book.edit([{ edit: 'sort', range, by: [{ column: 'Units', fill: '#990022' }] }]))
    expect(names()).toEqual(['pen', 'pad', 'ink', 'desk'])
    accepted(book.undo())
    expect(names()).toEqual(['ink', 'pen', 'desk', 'pad'])
    accepted(book.redo())
    expect(names()).toEqual(['pen', 'pad', 'ink', 'desk'])
  } finally {
    book.dispose()
  }
})
