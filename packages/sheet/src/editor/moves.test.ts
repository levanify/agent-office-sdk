import { Schema } from 'effect'
import { Amount, UserText } from '@office/core'
import { expect, it } from 'vitest'
import { columnKey, rowKey, SheetId } from '../model/ids.ts'
import { emptyParts } from '../model/sheet-parts.ts'
import { Sheet } from '../model/workbook.ts'
import { readSpot, writeBox } from '../model/address.ts'
import { groundOf, wholeMerges, type Ground } from './ground.ts'
import { edgeOfData, endOfSheet, regionAround, stepTo, turnWithin, type Direction } from './moves.ts'
import { choosing, oneCell, type Spot } from './states/choosing.ts'

const at = (text: string): Spot => {
  const box = readSpot(text)?.box
  return { row: box?.fromRow ?? 0, column: box?.fromColumn ?? 0 }
}
const name = ({ row, column }: Spot): string =>
  writeBox({ fromRow: row, toRow: row, fromColumn: column, toColumn: column })
function ground(
  filled: readonly string[],
  more: { readonly hidden?: readonly number[]; readonly merged?: string } = {},
): Ground {
  const merged = readSpot(more.merged ?? 'A1')?.box,
    parts = emptyParts()
  const sheet = new Sheet(
    Schema.decodeUnknownSync(SheetId)('w_1'),
    'One',
    merged === undefined || more.merged === undefined
      ? parts
      : {
          ...parts,
          merges: [
            {
              fromRow: rowKey(merged.fromRow),
              toRow: rowKey(merged.toRow),
              fromColumn: columnKey(merged.fromColumn),
              toColumn: columnKey(merged.toColumn),
            },
          ],
        },
  )
  for (const text of filled) {
    const box = readSpot(text)?.box
    if (box !== undefined)
      for (let r = box.fromRow; r <= box.toRow; r++)
        for (let c = box.fromColumn; c <= box.toColumn; c++)
          sheet.putCell(rowKey(r), columnKey(c), {
            typed: Schema.decodeUnknownSync(UserText)('x'),
            rich: undefined,
            formula: undefined,
            result: undefined,
            spilledFrom: undefined,
            style: 0,
          })
  }
  for (const row of more.hidden ?? [])
    sheet.putRowSize(rowKey(row), { hidden: true, level: Schema.decodeUnknownSync(Amount)(0), folded: false })
  return groundOf(sheet)
}
it('E12 jumps with Ctrl and an arrow as Excel does', () => {
  const g = ground(['B2:B5', 'B9', 'D2'])
  const jumps: readonly (readonly [string, Direction, string])[] = [
    ['B2', 'down', 'B5'],
    ['B5', 'down', 'B9'],
    ['B9', 'down', 'B1048576'],
    ['B1', 'down', 'B2'],
    ['B3', 'up', 'B2'],
    ['B2', 'up', 'B1'],
    ['B2', 'right', 'D2'],
    ['D2', 'right', 'XFD2'],
    ['A1', 'left', 'A1'],
    ['XFD2', 'left', 'D2'],
    ['B7', 'up', 'B5'],
  ]
  for (const [from, way, to] of jumps)
    expect(`${from} ${way} ${name(edgeOfData(g, at(from), way))}`).toBe(`${from} ${way} ${to}`)
})
it('S08 steps over hidden rows, and stays at the edge', () => {
  const g = ground(['A1:A9'], { hidden: [3, 4] })
  expect(name(stepTo(g, at('A2'), 'down'))).toBe('A5')
  expect(name(stepTo(g, at('A5'), 'up'))).toBe('A2')
  expect(name(stepTo(g, at('A1'), 'up'))).toBe('A1')
  expect(name(edgeOfData(g, at('A1'), 'down'))).toBe('A9')
})
it('S29 goes around a merged block as one cell', () => {
  const g = ground(['A1'], { merged: 'B2:C3' })
  expect(name(stepTo(g, at('B2'), 'right'))).toBe('D2')
  expect(name(stepTo(g, at('B2'), 'down'))).toBe('B4')
  expect(writeBox(wholeMerges(g, { fromRow: 1, toRow: 2, fromColumn: 1, toColumn: 2 }))).toBe('A1:C3')
})
it('S01 moves with Tab and Enter inside the chosen cells, over hidden rows and from one range to the next', () => {
  const g = ground(['A1'], { hidden: [2] }),
    walk = (way: Direction, steps: number): string => {
      let choice = choosing.step(
        choosing.step(choosing.step(oneCell(at('A1')), { kind: 'reach', to: at('B3') }), { kind: 'add', at: at('D5') }),
        { kind: 'turn', active: at('A1'), current: 0 },
      )
      const seen: string[] = []
      for (let i = 0; i < steps; i++) {
        const next = turnWithin(g, choice, way)
        if (next === undefined) return 'nowhere'
        choice = choosing.step(choice, { kind: 'turn', ...next })
        seen.push(name(choice.active))
      }
      return seen.join(' ')
    }
  expect(walk('right', 5)).toBe('B1 A3 B3 D5 A1')
  expect(walk('down', 5)).toBe('A3 B1 B3 D5 A1')
  expect(walk('left', 2)).toBe('D5 B3')
  expect(turnWithin(g, oneCell(at('A1')), 'down')).toBeUndefined()
})
it('S12 finds the block of data around a cell', () => {
  const g = ground(['B2:D4', 'E5', 'G2'])
  expect(writeBox(regionAround(g, at('C3')))).toBe('B2:E5')
  expect(name(endOfSheet(g))).toBe('G5')
})
