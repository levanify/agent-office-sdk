import type { Scalar } from '../model/cell.ts'
import type { Desk } from '../values/desk.ts'
import { largest } from '../model/extremes.ts'
import { Block, Range, Several, failures, type Value } from '../values/value.ts'
import { sized, together } from './whole-lists.ts'

export const mostCells = 4_000_000
export const isMany = (value: Value): boolean =>
  typeof value === 'object' &&
  value !== null &&
  (value instanceof Block || (value instanceof Range && !value.single) || value instanceof Several)
const reach = (
  blocks: readonly Block[],
  rows: number,
  across: number,
  side: 'rows' | 'columns',
  other: 'rows' | 'columns',
): number => {
  const filled = largest(
    blocks.map((b) => (b[side] === rows ? b.filled[side] : b[side])),
    0,
  )
  const isUneven = (b: Block): boolean =>
    (b[side] !== rows && (b[side] > 1 || b[other] > 1)) || (b[other] !== across && b[other] > 1)
  return filled < rows && blocks.some(isUneven) ? rows : filled
}
export function shapeOf(blocks: readonly Block[]): {
  readonly rows: number
  readonly columns: number
  readonly filledRows: number
  readonly filledColumns: number
} {
  const rows = largest(
      blocks.map((b) => b.rows),
      1,
    ),
    columns = largest(
      blocks.map((b) => b.columns),
      1,
    )
  return {
    rows,
    columns,
    filledRows: blocks.length === 0 ? rows : reach(blocks, rows, columns, 'rows', 'columns'),
    filledColumns: blocks.length === 0 ? columns : reach(blocks, columns, rows, 'columns', 'rows'),
  }
}
export function pick(block: Block, row: number, column: number): Scalar {
  const r = block.rows === 1 ? 0 : row,
    c = block.columns === 1 ? 0 : column
  return r < block.rows && c < block.columns ? block.at(r, c) : failures.missing
}
const restOf = (block: Block): Scalar => (block.rows === 1 && block.columns === 1 ? block.at(0, 0) : block.filled.rest)
const isWhole = ({ rows, columns, filled }: Block): boolean => filled.rows === rows && filled.columns === columns
function simply(
  desk: Desk,
  a: Block,
  b: Block | undefined,
  work: (a: Scalar, b: Scalar) => Scalar,
  by: string,
): Block | undefined {
  if (!isWhole(a) || (b !== undefined && !isWhole(b))) return undefined
  const alike = b === undefined || (a.rows === b.rows && a.columns === b.columns),
    { rows, columns } = alike || (b.rows === 1 && b.columns === 1) ? a : b
  if (
    (!alike && !(b.rows === 1 && b.columns === 1) && !(a.rows === 1 && a.columns === 1)) ||
    rows * columns > mostCells
  )
    return undefined
  const xs = a.values,
    ys = b?.values,
    size = rows * columns
  desk.spend(size / 8)
  const quick = ys === undefined ? undefined : together(by, xs, ys)
  if (quick !== undefined) return new Block(rows, columns, quick)
  const values = sized(size)
  if (alike) for (let i = 0; i < size; i++) values[i] = work(xs[i] ?? null, ys?.[i] ?? null)
  else if (xs.length === 1) {
    const x = xs[0] ?? null
    for (let i = 0; i < size; i++) values[i] = work(x, ys?.[i] ?? null)
  } else {
    const y = ys?.[0] ?? null
    for (let i = 0; i < size; i++) values[i] = work(xs[i] ?? null, y)
  }
  return new Block(rows, columns, values)
}
export function spread(
  desk: Desk,
  a: Block,
  b: Block | undefined,
  work: (a: Scalar, b: Scalar) => Scalar,
  by = '',
): Block {
  const simple = simply(desk, a, b, work, by)
  if (simple !== undefined) return simple
  const { rows, columns, filledRows, filledColumns } = shapeOf(b === undefined ? [a] : [a, b]),
    values: Scalar[] = []
  if (filledRows * filledColumns > mostCells) return desk.onlyExcelKnows()
  desk.spend((filledRows * filledColumns) / 8)
  const size = filledRows * filledColumns,
    flat = (block: Block): boolean =>
      block.rows === rows &&
      block.columns === columns &&
      block.filled.rows === filledRows &&
      block.filled.columns === filledColumns
  if (b !== undefined && flat(a) && flat(b)) {
    const xs = a.filled.values,
      ys = b.filled.values
    for (let i = 0; i < size; i++) values.push(work(xs[i] ?? null, ys[i] ?? null))
  } else if (flat(a) && (b === undefined || (b.rows === 1 && b.columns === 1))) {
    const xs = a.filled.values,
      y = b?.at(0, 0) ?? null
    for (let i = 0; i < size; i++) values.push(work(xs[i] ?? null, y))
  } else
    for (let r = 0; r < filledRows; r++)
      for (let c = 0; c < filledColumns; c++) values.push(work(pick(a, r, c), b === undefined ? null : pick(b, r, c)))
  const whole = filledRows === rows && filledColumns === columns
  return new Block(rows, columns, values, {
    rows: filledRows,
    columns: filledColumns,
    rest: whole ? null : work(restOf(a), b === undefined ? null : restOf(b)),
  })
}
const reader = (block: Block, rows: number, columns: number): ((row: number, column: number, at: number) => Scalar) => {
  const { filled } = block,
    { values } = filled
  if (block.rows === 1 && block.columns === 1) {
    const only = block.at(0, 0)
    return () => only
  }
  return block.rows === rows && block.columns === columns && filled.columns === columns
    ? (row, _, at) => (row < filled.rows ? (values[at] ?? null) : filled.rest)
    : (row, column) => pick(block, row, column)
}
class Results {
  readonly #desk: Desk
  readonly #values: Scalar[] = []
  readonly #larger: Block[] = []
  readonly #blocks = new Set<Block>()
  constructor(desk: Desk) {
    this.#desk = desk
  }
  get blocks(): ReadonlySet<Block> {
    return this.#blocks
  }
  get values(): readonly Scalar[] {
    return this.#values
  }
  add(value: Value): void {
    if (typeof value !== 'object' || value === null) {
      this.#values.push(value)
      return
    }
    const block = this.#desk.block(value)
    if (block.rows > 1 || block.columns > 1) {
      this.#larger[this.#values.length] = block
      this.#blocks.add(block)
      this.#values.push(null)
    } else this.#values.push(block.at(0, 0))
  }
  at(index: number, row: number, column: number): Scalar {
    const block = this.#larger[index]
    return block === undefined ? (this.#values[index] ?? null) : pick(block, row, column)
  }
  restAt(index: number): Scalar {
    const block = this.#larger[index]
    return block === undefined ? (this.#values[index] ?? null) : restOf(block)
  }
}
export function spreadResults(desk: Desk, blocks: readonly Block[], work: (values: readonly Scalar[]) => Value): Block {
  const { rows, columns, filledRows, filledColumns } = shapeOf(blocks),
    size = filledRows * filledColumns,
    found = new Results(desk)
  if (size > mostCells) return desk.onlyExcelKnows()
  const readers = blocks.map((b) => reader(b, rows, columns))
  for (let r = 0; r < filledRows; r++)
    for (let c = 0; c < filledColumns; c++) {
      const at = r * columns + c
      found.add(work(readers.map((read) => read(r, c, at))))
    }
  const whole = filledRows === rows && filledColumns === columns
  if (!whole) found.add(work(blocks.map(restOf)))
  const rest = whole ? null : found.restAt(size),
    { values } = found,
    larger = [...found.blocks]
  if (larger.length === 0)
    return new Block(rows, columns, whole ? values : values.slice(0, size), {
      rows: filledRows,
      columns: filledColumns,
      rest,
    })
  const outRows = largest(
      larger.map((b) => b.rows),
      rows,
    ),
    outColumns = largest(
      larger.map((b) => b.columns),
      columns,
    )
  const same =
    rows === outRows && columns === outColumns && larger.every((b) => b.rows === outRows && b.columns === outColumns)
  const tall = same
      ? largest(
          larger.map((b) => b.filled.rows),
          filledRows,
        )
      : outRows,
    wide = same
      ? largest(
          larger.map((b) => b.filled.columns),
          filledColumns,
        )
      : outColumns
  if (tall * wide > mostCells) return desk.onlyExcelKnows()
  const out: Scalar[] = []
  for (let r = 0; r < tall; r++)
    for (let c = 0; c < wide; c++) {
      const y = rows === 1 ? 0 : r,
        x = columns === 1 ? 0 : c
      out.push(
        y >= rows || x >= columns
          ? failures.missing
          : found.at(y < filledRows && x < filledColumns ? y * filledColumns + x : size, r, c),
      )
    }
  return new Block(outRows, outColumns, out, { rows: tall, columns: wide, rest })
}
