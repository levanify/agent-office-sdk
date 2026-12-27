import { describe, expect, it } from 'vitest'
import { shownValue } from '../model/cell.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import { writtenWorkbook, type WrittenBook } from '../calculator/written-workbook.ts'
import { calculatorOf } from '../calculator/calculate.ts'
import { atNine, calculated, contextOf, done, openSheet, type OpenSheet } from './on-the-rich-workbook.ts'

const asks = {
  A1: '=SHEETS()',
  A2: '=IFERROR(SHEET("New"),"none")',
  A3: '=IFERROR(INDIRECT("New!A1"),"none")',
  A4: '=IFERROR(INDIRECT("New!B"&1)+1,"none")',
  A5: '=IFERROR(New!A1*2,"none")',
  A6: '=SUM(A7:A8)',
  A7: 3,
  A8: '=A7*2',
  A9: '=ISREF(INDIRECT("New!A1"))',
  A10: '=IFERROR(Later+1,"none")',
}
const T = { A1: '=S!A6+1' },
  names = { Later: '=New!$A$1' },
  start = (): OpenSheet => openSheet(calculated(writtenWorkbook({ sheets: { S: asks, T }, names }))),
  written = { A1: 5, B1: '=A1*2' }
const shown = (its: WorkbookReader): Readonly<Record<string, readonly unknown[]>> =>
  Object.fromEntries(
    its.sheets.map((sheet) => [
      sheet.name,
      [...sheet.filledRows].flatMap(([, line]) => [...line].map(([, cell]) => shownValue(cell))),
    ]),
  )
const wholly = (sheets: WrittenBook['sheets']): ReturnType<typeof shown> =>
  shown(openSheet(calculated(writtenWorkbook({ sheets, names }))).reader)
const add = { edit: 'addSheet', name: 'New' } as const
const write = { edit: 'setCells', at: 'New!A1', values: [[5, '=A1*2']] } as const
describe('a new empty sheet', () => {
  it.each([
    ['at the end', [[add]], { S: asks, T, New: {} }],
    ['at the end, and then written', [[add], [write]], { S: asks, T, New: written }],
    ['written in the same request', [[add, write]], { S: asks, T, New: written }],
    ['two of them', [[add, { edit: 'addSheet', name: 'Second' }], [write]], { S: asks, T, New: written, Second: {} }],
    ['two, one after the other', [[add], [{ edit: 'addSheet', name: 'Second' }]], { S: asks, T, New: {}, Second: {} }],
    ['in the middle', [[{ ...add, position: 2 }], [write]], { S: asks, New: written, T }],
    [
      'with rows of its own',
      [[add, { edit: 'insertRows', before: 'New!1', count: 2 }], [write]],
      { S: asks, T, New: written },
    ],
  ])('S14 is noticed by everything that asks for sheets: %s', (_, requests, sheets) => {
    const file = start()
    for (const edits of requests) done(file.request(edits, contextOf(), atNine))
    expect(shown(file.reader)).toEqual(wholly(sheets))
  })
  it('S14 comes back the same after undo', () => {
    const file = start(),
      before = shown(file.reader),
      change = done(file.request([add, write], contextOf(), atNine))
    file.takeBack(change)
    expect(shown(file.reader)).toEqual(before)
    done(file.request([add, write], contextOf('u_1', 'm'), atNine))
    expect(shown(file.reader)).toEqual(wholly({ S: asks, T, New: written }))
  })
  it('S14 leaves the other formulas alone when it comes at the end', () => {
    const file = openSheet(calculated(writtenWorkbook({ sheets: { S: { A1: 1, A2: '=A1+1', A3: '=A2+1' } } })))
    done(file.request([add], contextOf(), atNine))
    expect(calculatorOf(file.reader)?.worked).toBe(0)
  })
})
