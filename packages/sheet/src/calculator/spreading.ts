import type { Scalar } from '../model/cell.ts'
import type { Desk } from '../values/desk.ts'
import { largest } from '../values/extremes.ts'
import { Block, Range, Several, failures, type Value } from '../values/value.ts'

const mostCells = 4_000_000
export const isMany = (value: Value): boolean => typeof value === 'object' && value !== null && (value instanceof Block || value instanceof Range && !value.single || value instanceof Several)
const reach = (blocks: readonly Block[], rows: number, side: 'rows' | 'columns', other: 'rows' | 'columns'): number => {
  const filled = Math.max(...blocks.map((b) => b[side] === rows ? b.filled[side] : b[side]))
  return filled < rows && blocks.some((b) => b[side] !== rows && (b[side] > 1 || b[other] > 1)) ? rows : filled
}
export function shapeOf(blocks: readonly Block[]): { readonly rows: number; readonly columns: number; readonly filledRows: number; readonly filledColumns: number } {
  const rows = Math.max(1, ...blocks.map((b) => b.rows)), columns = Math.max(1, ...blocks.map((b) => b.columns))
  return { rows, columns, filledRows: blocks.length === 0 ? rows : reach(blocks, rows, 'rows', 'columns'), filledColumns: blocks.length === 0 ? columns : reach(blocks, columns, 'columns', 'rows') }
}
export function pick(block: Block, row: number, column: number): Scalar {
  const r = block.rows === 1 ? 0 : row, c = block.columns === 1 ? 0 : column
  return r < block.rows && c < block.columns ? block.at(r, c) : failures.missing
}
const restOf = (block: Block): Scalar => block.rows === 1 && block.columns === 1 ? block.at(0, 0) : block.filled.rest
export function spread(desk: Desk, a: Block, b: Block | undefined, work: (a: Scalar, b: Scalar) => Scalar): Block {
  const { rows, columns, filledRows, filledColumns } = shapeOf(b === undefined ? [a] : [a, b]), values: Scalar[] = []
  if (filledRows * filledColumns > mostCells) return desk.onlyExcelKnows()
  desk.spend(filledRows * filledColumns / 8)
  const size = filledRows * filledColumns, flat = (block: Block): boolean => block.rows === rows && block.columns === columns && block.filled.rows === filledRows && block.filled.columns === filledColumns
  if (b !== undefined && flat(a) && flat(b)) { const xs = a.filled.values, ys = b.filled.values; for (let i = 0; i < size; i++) values.push(work(xs[i] ?? null, ys[i] ?? null)) }
  else if (flat(a) && (b === undefined || b.rows === 1 && b.columns === 1)) { const xs = a.filled.values, y = b?.at(0, 0) ?? null; for (let i = 0; i < size; i++) values.push(work(xs[i] ?? null, y)) }
  else for (let r = 0; r < filledRows; r++) for (let c = 0; c < filledColumns; c++) values.push(work(pick(a, r, c), b === undefined ? null : pick(b, r, c)))
  const whole = filledRows === rows && filledColumns === columns
  return new Block(rows, columns, values, { rows: filledRows, columns: filledColumns, rest: whole ? null : work(restOf(a), b === undefined ? null : restOf(b)) })
}
export function spreadResults(desk: Desk, blocks: readonly Block[], work: (values: readonly Scalar[]) => Value): Block {
  const { rows, columns, filledRows, filledColumns } = shapeOf(blocks), found: Block[] = []
  if (filledRows * filledColumns > mostCells) return desk.onlyExcelKnows()
  for (let r = 0; r < filledRows; r++) for (let c = 0; c < filledColumns; c++) found.push(desk.block(work(blocks.map((b) => pick(b, r, c)))))
  const whole = filledRows === rows && filledColumns === columns, rest = whole ? undefined : desk.block(work(blocks.map(restOf)))
  const all = rest === undefined ? found : [...found, rest], larger = all.some((b) => b.rows > 1 || b.columns > 1)
  if (!larger) return new Block(rows, columns, found.map((b) => b.at(0, 0)), { rows: filledRows, columns: filledColumns, rest: rest?.at(0, 0) ?? null })
  const outRows = largest(all.map((b) => b.rows), rows), outColumns = largest(all.map((b) => b.columns), columns)
  const same = all.every((b) => (b.rows === outRows || b.rows === 1 && b.columns === 1) && (b.columns === outColumns || b.rows === 1 && b.columns === 1)) && rows === outRows && columns === outColumns
  const tall = same ? largest(all.map((b) => b.rows === 1 && b.columns === 1 ? 1 : b.filled.rows), filledRows) : outRows, wide = same ? largest(all.map((b) => b.rows === 1 && b.columns === 1 ? 1 : b.filled.columns), filledColumns) : outColumns
  if (tall * wide > mostCells) return desk.onlyExcelKnows()
  const values: Scalar[] = []
  for (let r = 0; r < tall; r++) for (let c = 0; c < wide; c++) {
    const y = rows === 1 ? 0 : r, x = columns === 1 ? 0 : c, from = y >= rows || x >= columns ? undefined : y < filledRows && x < filledColumns ? found[y * filledColumns + x] : rest
    values.push(from === undefined ? failures.missing : pick(from, r, c))
  }
  return new Block(outRows, outColumns, values, { rows: tall, columns: wide, rest: rest === undefined ? null : restOf(rest) })
}
