import { readFile } from 'node:fs/promises'
import { isRefusal, type Refusal } from '@office/core'
import { loadFonts, shelfContext } from '@office/draw'
import { attribute, childrenOf, checkPackage, OfficePackage } from '@office/ooxml'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'
import { fontFolder } from '../access/office-with-real-files.ts'

function accepted<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw Error(result.message)
  return result
}
it('S14 grows competing text, numeric and relative formula rules only with the complete table body [cap:SH-16] [cap:CMD-SPREADSHEET-SET-CONDITIONAL-FORMATS]', async () => {
  const context = shelfContext(),
    host = { context: () => context }
  const book = workbooks.create('Flags', host)
  const fonts = await loadFonts((file) => readFile(new URL(file, fontFolder)))
  const cells = 'Sheet1!A4:B5'
  const colour = (current: typeof book) =>
    JSON.stringify(accepted(accepted(current.range(cells)).pages(fonts)).page(0)).toUpperCase()
  const inspect = () => {
    const bytes = accepted(book.exportOffice()).bytes,
      pack = OfficePackage.open(bytes)
    expect(checkPackage(pack)).toEqual([])
    const areas = childrenOf(pack.xml('xl/worksheets/sheet1.xml'), 'conditionalFormatting').map((item) =>
      attribute(item, 'sqref'),
    )
    return { areas, bytes }
  }
  try {
    accepted(
      book.edit([
        {
          edit: 'setCells',
          at: 'Sheet1!A1',
          values: [
            ['Status', 'Sales'],
            ['Open', 1],
            ['Paid', 2],
          ],
        },
        { edit: 'setCells', at: 'Sheet1!F1', values: [[10]] },
        { edit: 'setTable', name: 'Orders', range: 'Sheet1!A1:B3' },
        {
          edit: 'setConditionalFormats',
          range: 'Sheet1!A2:A3',
          rules: [{ when: 'text', is: 'contains', text: 'Late', look: { fill: '#561123' } }],
        },
        {
          edit: 'setConditionalFormats',
          range: 'Sheet1!B2:B3',
          rules: [
            { when: 'value', is: 'lessThan', value: 0, look: { fill: '#CE1234' } },
            { when: 'formula', formula: '=B2>$F$1', look: { fill: '#12AB34' } },
          ],
        },
        {
          edit: 'setConditionalFormats',
          range: 'Sheet1!A3:B3',
          keepOthers: true,
          rules: [{ when: 'notBlanks', look: { italic: true } }],
        },
        { edit: 'setConditionalFormats', range: 'Sheet1!D2:D3', rules: [{ when: 'notBlanks', look: { bold: true } }] },
      ]),
    )
    const before = inspect().areas
    expect(before).toContain('B2:B3')
    accepted(
      book.edit([
        {
          edit: 'setCells',
          at: 'Sheet1!A4',
          values: [
            ['Late', -1],
            ['Late', 12],
          ],
        },
      ]),
    )
    const after = inspect()
    expect(after.areas).toContain('B2:B5')
    expect(after.areas).toContain('A2:A5')
    expect(after.areas).toContain('D2:D3')
    expect(after.areas).toContain('A3:B3')
    const copy = accepted(workbooks.importOffice(after.bytes, 'Orders.xlsx', host))
    try {
      for (const current of [book, copy]) {
        const drawing = colour(current)
        for (const rgb of ['561123', 'CE1234', '12AB34']) expect(drawing).toContain(rgb)
        accepted(current.edit([{ edit: 'setCells', at: 'Sheet1!F1', values: [[16]] }]))
        expect(colour(current)).not.toContain('12AB34')
        accepted(current.undo())
        expect(colour(current)).toContain('12AB34')
      }
    } finally {
      copy.dispose()
    }
    accepted(book.undo())
    expect(inspect().areas).toEqual(before)
    accepted(book.redo())
    expect(inspect().areas).toEqual(after.areas)
  } finally {
    book.dispose()
  }
})
