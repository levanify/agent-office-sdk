import { describe, expect, it } from 'vitest'
import { everyEdit } from './every-edit.data.ts'
import { atNine, calculated, contextOf, done, openSheet, type OpenSheet } from './on-the-rich-workbook.ts'
import { stateText } from './state-text.ts'
import { made, type Asked } from './trying-edits.ts'

const lines = (): OpenSheet => made({ S: { A1: 'Line', B1: 'x', C1: 'y', D1: 'g', A2: 'Rent', B2: 10, C2: 12, D2: '=C2/B2-1', A3: 'Travel', B3: 20, C3: 18, D3: '=C3/B3-1', A4: 'Cloud', B4: 30, C4: 45, D4: '=C4/B4-1', A5: 'Sum', B5: '=SUM(B2:B4)', C5: '=SUM(C2:C4)', D5: '=C5/B5-1' } })
const typed: Asked = { edit: 'setCells', at: 'S!B2', values: [[11], [21], [31]] }, byName: Asked = { edit: 'sort', range: 'S!A2:D4', headings: false, by: [{ column: 'A', descending: false }] }, byGrowth: Asked = { ...byName, by: [{ column: 'D', descending: true }] }
const backAsItWas = (file: OpenSheet, edits: readonly Asked[]): boolean | 'refused' => {
  const before = stateText(file.reader), change = file.request(edits, contextOf(), atNine)
  if ('refusal' in change) return 'refused'
  file.takeBack(done(change))
  return stateText(file.reader) === before
}

describe('several edits of one request, taken back', () => {
  for (const [says, edits] of [
    ['numbers, then a sort by name', [typed, byName]], ['numbers, then a sort by their results', [typed, byGrowth]], ['a sort, then numbers', [byGrowth, typed]], ['two sorts', [byGrowth, byName, byGrowth]], ['a deleted column, then a sort', [{ edit: 'deleteColumns', columns: 'S!B:B' }, byName]],
    ['numbers, then moved cells', [typed, { edit: 'moveCells', from: 'S!A2:D2', to: 'S!A9' }, typed]], ['a sort, a line put in, a sort by results', [byName, { edit: 'insertRows', before: 'S!3', values: [['New', 5, 6, '=C3/B3-1']] }, byGrowth]],
  ] as const) it(`A01 every number stands in its own row again: ${says}`, () => { expect(backAsItWas(lines(), edits)).toBe(true) })
  it('A01 a result that could not be worked out is none again, after the circle was gone for a moment', () => {
    const circle = (): OpenSheet => made({ S: { A1: 'x', B1: 'y', C1: 'z', A2: 4, B2: '=100/B5', C2: 2.5, D2: '=B2*C2', A3: 6, B3: 6, C3: 3, D3: '=B3*C3', A4: 8, B4: 8, C4: 1.5, D4: '=B4*C4', A5: 'All', B5: '=SUM(B2:B4)', C5: '=D5/B5', D5: '=SUM(D2:D4)' } }), file = circle(), before = stateText(file.reader)
    const change = done(circle().request([{ edit: 'deleteRows', rows: 'S!2:3' }, { edit: 'setStyle', range: 'S!B5:C5', numberFormat: '#,##0,' }], contextOf(), atNine))
    for (const _ of [1, 2]) file.takeBack(done(file.accept(change.edits, atNine, {}, 'undo')))
    expect(stateText(file.reader)).toBe(before)
  })
  it('A01 the same numbers typed again after they were taken back are worked out again', () => {
    const file = lines(), change = done(file.request([typed], contextOf(), atNine)), after = stateText(file.reader)
    file.takeBack(change)
    file.replay({ edits: change.edits, results: undefined })
    file.settle(atNine)
    expect(stateText(file.reader)).toBe(after)
  })
  const rich = calculated(), firsts: readonly Asked[] = everyEdit.filter((c) => ['setCells', 'sort', 'insertRows', 'moveCells'].includes(c.edit)).flatMap((c) => c.inputs.slice(0, 1).map((input) => ({ edit: c.edit, ...input })))
  for (const first of firsts) it(`A01 ${first.edit} with any other edit leaves nothing behind`, () => {
    const pairs = everyEdit.flatMap((c) => c.inputs.slice(0, 1).map((input): Asked => ({ edit: c.edit, ...input }))), left = pairs.flatMap((other) => [[first, other], [other, first]].flatMap((edits) => (backAsItWas(openSheet(rich), edits) === false ? [edits.map((e) => e.edit).join(' and ')] : [])))
    expect(left).toEqual([])
  })
})
