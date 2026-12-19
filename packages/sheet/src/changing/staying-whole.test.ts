import { describe, expect, it } from 'vitest'
import { writeBox, type Box } from '../model/address.ts'
import { span } from '../model/boxes.ts'
import { moveWay, shiftWay, staysWhole, type Way } from './shift-cells.ts'
import { doing, made, refusedFor } from './trying-edits.ts'

const near = span(1, 4), boxes: readonly Box[] = near.flatMap((fromRow) => span(fromRow, Math.min(4, fromRow + 1)).flatMap((toRow) => near.flatMap((fromColumn) => span(fromColumn, Math.min(4, fromColumn + 1)).map((toColumn) => ({ fromRow, toRow, fromColumn, toColumn }))))), block: Box = { fromRow: 2, toRow: 3, fromColumn: 2, toColumn: 3 }
function cellByCell(way: Way, box: Box): boolean {
  const goes = span(box.fromRow, box.toRow).flatMap((row) => span(box.fromColumn, box.toColumn).map((column) => { const next = way.cell(row, column); return next === 'same' ? '0/0' : next === 'gone' ? 'gone' : `${next.row - row}/${next.column - column}` }))
  return new Set(goes).size === 1
}
const ways: readonly (readonly [string, Way])[] = boxes.flatMap((box) => [
  ...(['down', 'up', 'left', 'right'] as const).map((side) => [`${writeBox(box)} ${side}`, shiftWay(box, side)] as const),
  ...[-2, -1, 0, 1, 2].flatMap((rows) => [-2, -1, 0, 1, 2].flatMap((columns) => (rows === 0 && columns === 0 || box.fromRow + rows < 1 || box.fromColumn + columns < 1 ? [] : [[`${writeBox(box)} by ${rows} and ${columns}`, moveWay(box, rows, columns, false)] as const]))),
])

describe('cells that belong together move together or not at all', () => {
  for (const held of [block, { ...block, toColumn: 2 }, { ...block, toRow: 2 }]) it(`S11 the rule gives what following every cell gives, for ${writeBox(held)}`, () => {
    expect(ways.filter(([, way]) => staysWhole(way, held) !== cellByCell(way, held)).map(([says]) => says)).toEqual([])
  })
  it('S11 part of a sensitivity table stays where it is, even where its two parts would make a block of the same size again', () => {
    const file = doing(made({ S: { A1: 5, B1: '=A1*2', A2: 1, A3: 2, A4: 3 } }), { edit: 'setSensitivityTable', range: 'S!A1:B4', columnInput: 'S!D9' })
    for (const [from, to] of [['S!B3:C4', 'S!A2'], ['S!B3:B4', 'S!B5'], ['S!A2:B2', 'S!D2'], ['S!D1:E2', 'S!B1']]) expect([from, to, refusedFor(file, { edit: 'moveCells', from, to })]).toEqual([from, to, 'would_split'])
  })
})
