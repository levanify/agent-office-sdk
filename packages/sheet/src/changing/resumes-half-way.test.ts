import type { HalfDone, RawEdit, Recorded, SettledMidway } from '@office/core'
import { expect, it } from 'vitest'
import { writtenWorkbook, type WrittenCell } from '../calculator/written-workbook.ts'
import { saveSnapshot } from '../file/snapshot.ts'
import { atNine, contextOf, openSheet, type OpenSheet } from './on-the-rich-workbook.ts'
import { valueIn } from './reading-values.ts'
import { stateText } from './state-text.ts'

const rows = 3_000,
  heavy = 40
function table(): Uint8Array {
  const cells: Record<string, WrittenCell> = {}
  for (let row = 1; row <= rows; row++) {
    cells[`A${row}`] = row
    if (row <= heavy) cells[`B${row}`] = `=SUMPRODUCT((A$1:A$${rows}<=A${row})*SQRT(A$1:A$${rows}))`
  }
  const file = openSheet(saveSnapshot(writtenWorkbook({ sheets: { S: cells } })))
  file.settle(atNine)
  return file.save()
}
function inParts(bytes: Uint8Array, file: OpenSheet, edits: readonly RawEdit[], atMost: number) {
  let resumes: HalfDone | undefined, made: Recorded | undefined
  const context = contextOf()
  while (made === undefined) {
    const tried = file.request(edits, context, { ...atNine, atMost, resumes })
    if (!('refusal' in tried)) made = tried
    else if (tried.unsettled === undefined) throw new Error(tried.refusal.message)
    else {
      const { unsettled } = tried,
        { edits: done, undo, touched, midway = [] } = unsettled,
        { after, before, count, meant } = openSheet(bytes).settledWith(unsettled, atNine),
        next: SettledMidway = {
          after,
          before,
          count,
          ...(meant === undefined ? {} : { meant }),
          editsBefore: done.length,
        }
      resumes = { edits: done, undo, touched, midway: [...midway, next] }
    }
  }
  return { made, parts: resumes?.midway.length ?? 0 }
}
it.each([
  [
    'a fill of formulas that the same request wrote',
    [
      { edit: 'setCells', at: 'S!A1', values: [[5_000]] },
      { edit: 'setCells', at: 'S!C1', values: [['=INDEX(A1:A3,2)*B1']] },
      { edit: 'fillCells', range: 'S!C1:E1', direction: 'right' },
      { edit: 'setCells', at: 'S!H1', values: [[`=SUM(B1:B${heavy})`]] },
    ],
  ],
  [
    'values taken from formulas that it changed, twice',
    [
      { edit: 'setCells', at: 'S!A1', values: [[5_000]] },
      { edit: 'copyCells', from: 'S!B1:B9', to: 'S!D1', what: 'values' },
      { edit: 'setCells', at: 'S!A2', values: [['=D1/2']] },
      { edit: 'copyCells', from: 'S!B1:B9', to: 'S!E1', what: 'values' },
      { edit: 'setCells', at: 'S!A3', values: [['=E2-E1']] },
    ],
  ],
] satisfies readonly (readonly [string, readonly RawEdit[]])[])(
  'A01 S19 calculates %s in parts, with the same outcome as in one go',
  (_name, edits) => {
    const bytes = table(),
      whole = openSheet(bytes),
      file = openSheet(bytes),
      copy = openSheet(bytes),
      start = stateText(file.reader)
    const once = whole.request(edits, contextOf(), atNine)
    expect('refusal' in once).toBe(false)
    const { made, parts } = inParts(bytes, file, edits, 20_000)
    expect(parts).toBeGreaterThan(0)
    expect(stateText(file.reader)).toBe(stateText(whole.reader))
    expect(valueIn(file.reader, 'S!B1')).toBe(valueIn(whole.reader, 'S!B1'))
    copy.replay(made)
    expect(stateText(copy.reader)).toBe(stateText(file.reader))
    file.takeBack(made)
    expect(stateText(file.reader)).toBe(start)
  },
)
