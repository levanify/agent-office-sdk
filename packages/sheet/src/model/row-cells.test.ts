import { expect, it } from 'vitest'
import { UserText } from '@office/core'
import type { Cell } from './cell.ts'
import { FormulaShapes } from './formula-shape.ts'
import { columnKey, rowKey, type ColumnKey } from './ids.ts'
import { RowCells } from './row-cells.ts'

const bare = { typed: null, rich: undefined, formula: undefined, result: undefined, spilledFrom: undefined, style: 0 }
const owner = (column: number) => ({ row: rowKey(1), column: columnKey(column) })
const kinds: readonly ((n: number) => Cell)[] = [
  (n) => ({ ...bare, typed: n / 7, style: n }),
  (n) => ({ ...bare, typed: `word ${n}` }),
  () => ({ ...bare, style: 3 }),
  () => ({ ...bare, typed: { error: '#N/A' } }),
  (n) => ({ ...bare, typed: n % 2 === 0, style: 2_000_000 }),
  (n) => ({ ...bare, spilledFrom: owner(n % 3), result: { state: 'calculated', value: n } }),
  (n) => ({ ...bare, spilledFrom: owner(n), result: { state: 'may_be_old', lastKnown: 'old' }, style: 5 }),
  (n) => ({ ...bare, spilledFrom: owner(n % 5), result: { state: 'missing' } }),
  (n) => ({ ...bare, spilledFrom: owner(n % 5) }),
  () => ({
    ...bare,
    formula: { kind: 'plain', parts: ['1+1'], area: undefined },
    result: { state: 'saved', value: 2 },
  }),
  () => ({ ...bare, typed: UserText.parse('rich'), rich: [{ text: UserText.parse('rich') }] }),
]
it('T06 keeps the cells of a row as a map does, while cells come, change and go', () => {
  const kept = new Map<ColumnKey, Cell>()
  let row = new RowCells(rowKey(1), new FormulaShapes()),
    seed = 7
  const next = (most: number): number => (seed = (seed * 48_271) % 2_147_483_647) % most
  for (let turn = 0; turn < 4_000; turn++) {
    const column = columnKey(next(4) === 0 ? 4_294_967_296 + next(5) : 1 + next(200))
    if (next(3) === 0) {
      kept.delete(column)
      row.delete(column)
    } else {
      const cell = kinds[next(kinds.length)]?.(next(300)) ?? bare
      kept.set(column, cell)
      row.put(column, cell)
    }
    if (turn % 500 === 0) row = new RowCells(rowKey(1), new FormulaShapes(), row)
    expect(row.get(column)).toEqual(kept.get(column))
    expect(row.size).toBe(kept.size)
  }
  expect(new Map(row)).toEqual(kept)
  expect([...row.keys()].every((column) => row.has(column))).toBe(true)
})
it('T06 passes every cell of a row once while a loop takes them away', () => {
  const row = new RowCells(rowKey(1), new FormulaShapes()),
    seen: number[] = []
  for (let n = 1; n <= 9; n++) row.put(columnKey(n), { ...bare, typed: n })
  for (const column of row.keys()) {
    seen.push(column)
    row.delete(column)
  }
  expect([seen, row.size]).toEqual([[1, 2, 3, 4, 5, 6, 7, 8, 9], 0])
})
