import { Schema } from 'effect'
import { expect, it } from 'vitest'
import type { Formula, Reference } from './cell.ts'
import { FormulaShapes } from './formula-shape.ts'
import { columnKey, rowKey, SheetId } from './ids.ts'

const cellAt = (row: number, column: number, still: boolean, sheet?: string): Reference => ({
  sheet: sheet === undefined ? undefined : Schema.decodeUnknownSync(SheetId)(sheet),
  lastSheet: undefined,
  shape: 'cell',
  area: { fromRow: rowKey(row), fromColumn: columnKey(column), toRow: rowKey(row), toColumn: columnKey(column) },
  fixed: { fromRow: still, fromColumn: still, toRow: still, toColumn: still },
})
const growth = (row: number, column: number): Formula => ({
  kind: 'plain',
  parts: [cellAt(row, column - 1, false), '*(1+', cellAt(5, 2, true, 'w_2'), ')'],
  area: undefined,
})
it('T06 keeps one copy of a formula that is repeated across a row, with its fixed inputs', () => {
  const shapes = new FormulaShapes(),
    first = shapes.of(growth(9, 4), rowKey(9), columnKey(4)),
    second = shapes.of(growth(9, 5), rowKey(9), columnKey(5)),
    lower = shapes.of(growth(70, 30), rowKey(70), columnKey(30))
  expect(second).toBe(first)
  expect(lower).toBe(first)
  expect(first.at(rowKey(70), columnKey(30))).toEqual(growth(70, 30))
  expect(first.at(rowKey(9), columnKey(4)).parts).toEqual(growth(9, 4).parts)
})
it('T06 keeps formulas apart that differ in a fixed input, a word or an area', () => {
  const shapes = new FormulaShapes(),
    at = [rowKey(9), columnKey(4)] as const,
    area = { fromRow: rowKey(9), fromColumn: columnKey(4), toRow: rowKey(12), toColumn: columnKey(4) },
    formulas: readonly Formula[] = [
      growth(9, 4),
      { ...growth(9, 4), parts: [cellAt(9, 3, false), '*(1+', cellAt(6, 2, true, 'w_2'), ')'] },
      { ...growth(9, 4), parts: [cellAt(9, 3, false), '*(1+', cellAt(5, 2, false, 'w_2'), ')'] },
      { ...growth(9, 4), parts: [cellAt(9, 3, false), '*(1-', cellAt(5, 2, true, 'w_2'), ')'] },
      { ...growth(9, 4), kind: 'dynamic', area },
      { ...growth(9, 4), kind: 'array', area: { ...area, toRow: rowKey(13) } },
    ]
  expect(new Set(formulas.map((f) => shapes.of(f, ...at))).size).toBe(formulas.length)
  for (const formula of formulas) expect(shapes.of(formula, ...at).at(...at)).toEqual(formula)
})
