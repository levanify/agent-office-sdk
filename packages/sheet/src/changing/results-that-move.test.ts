import { Schema } from 'effect'
import { ChangeId, LocalCopy, RequestId, Revision, type RawEdit, type Recorded } from '@office/core'
import { expect, it } from 'vitest'
import { writtenWorkbook } from '../calculator/written-workbook.ts'
import { saveSnapshot } from '../file/snapshot.ts'
import { sheet } from '../public.ts'
import { atNine, contextOf, done, openSheet } from './on-the-rich-workbook.ts'
import { stateText } from './state-text.ts'

const sums = { A1: 1, A2: 2, B1: 5, B2: 7, D1: '=SUM(A1:A3)', E1: '=D1*2', D2: '=A2*1', D3: '=A1*1' },
  move = { edit: 'moveCells', from: 'Plan!D1:E1', to: 'Plan!G5' }
function start(spills: boolean): Uint8Array {
  const file = openSheet(
    saveSnapshot(
      writtenWorkbook({
        sheets: { Plan: { ...sums, K1: spills ? '=SEQUENCE(2)' : 9 }, Model: { A1: 1, B1: '=Plan!D1*2', K1: 4 } },
      }),
    ),
  )
  file.settle(atNine)
  return file.save()
}
const changed = (recorded: Recorded) => ({
  id: Schema.decodeUnknownSync(ChangeId)('h_1'),
  revision: Schema.decodeUnknownSync(Revision)(1),
  changeId: 'c1',
  by: 'u_1',
  byName: 'Ann',
  via: 'web' as const,
  session: 's',
  at: atNine.now,
  requestId: Schema.decodeUnknownSync(RequestId)('q_1'),
  undoes: [],
  says: 'Changed',
  recorded,
})
const alters: readonly (readonly [string, RawEdit])[] = [
    ['a number is typed', { edit: 'setCells', at: 'Plan!A1', values: [[100]] }],
    ['numbers are pushed out', { edit: 'insertCells', range: 'Plan!A1:A2', shift: 'right' }],
    ['a row of them goes', { edit: 'deleteRows', rows: 'Plan!2:2' }],
  ],
  moves: readonly (readonly [string, readonly RawEdit[]])[] = [
    ['on the sheet', [move]],
    ['to another sheet', [{ ...move, to: 'Model!C1' }]],
    ['twice', [move, { edit: 'moveCells', from: 'Plan!G5:H5', to: 'Model!C1' }]],
    ['by cells above it', [{ edit: 'insertCells', range: 'Plan!D1:E1', shift: 'down' }]],
    ['by cells that go beside it', [{ edit: 'deleteCells', range: 'Plan!C1:C3', shift: 'left' }]],
    [
      'with cells beside it that go',
      [
        { edit: 'moveCells', from: 'Plan!D1:E3', to: 'Plan!G5' },
        { edit: 'deleteRows', rows: 'Plan!7:7' },
      ],
    ],
    ['by a copy of it', [{ ...move, edit: 'copyCells' }]],
    ['by a copy of the sheet', [{ edit: 'copySheet', sheet: 'Plan', name: 'Plan 2' }]],
    ['by sorting', [{ edit: 'sort', range: 'Plan!D1:D3', headings: false, by: [{ column: 'D', descending: true }] }]],
  ]
const cases = [true, false].flatMap((spills) =>
  alters.flatMap(([alter, first]) =>
    moves.map(([way, then]) => ({ spills, alter, way, edits: [first, ...then] }) as const),
  ),
)
it.each(cases)(
  'A10 gives every copy the same numbers when $alter and the sum moves $way in one change (spills: $spills)',
  ({ spills, edits }) => {
    const bytes = start(spills),
      server = openSheet(bytes),
      other = openSheet(bytes),
      mine = new LocalCopy(sheet, bytes, 0),
      before = stateText(other.reader),
      waiting = mine.edit(edits, contextOf(), 'c1', 'Changed')
    const recorded = done(
      'refusal' in waiting ? server.request(edits, contextOf(), atNine) : server.accept(waiting.recorded.edits, atNine),
    )
    other.replay(recorded)
    mine.take(changed(recorded))
    const right = stateText(server.reader)
    expect([stateText(other.reader) === right, stateText(mine.reader) === right]).toEqual([true, true])
    other.takeBack(recorded)
    expect(stateText(other.reader)).toBe(before)
  },
)
