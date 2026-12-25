import type { ErrorCode, Scalar } from '../model/cell.ts'

export class Range {
  readonly sheet: number
  readonly fromRow: number
  readonly fromColumn: number
  readonly toRow: number
  readonly toColumn: number
  readonly #cell: number
  constructor(sheet: number, fromRow: number, fromColumn: number, toRow: number, toColumn: number, cell = -1) {
    this.sheet = sheet
    this.fromRow = fromRow
    this.fromColumn = fromColumn
    this.toRow = toRow
    this.toColumn = toColumn
    this.#cell = cell
  }
  get cell(): number {
    return this.#cell
  }
  get rows(): number {
    return this.toRow - this.fromRow + 1
  }
  get columns(): number {
    return this.toColumn - this.fromColumn + 1
  }
  get start(): number {
    return this.columns === 1 ? this.fromRow : this.fromColumn
  }
  get single(): boolean {
    return this.fromRow === this.toRow && this.fromColumn === this.toColumn
  }
  holds(other: Range): boolean {
    return (
      this.sheet === other.sheet &&
      this.fromRow <= other.fromRow &&
      this.toRow >= other.toRow &&
      this.fromColumn <= other.fromColumn &&
      this.toColumn >= other.toColumn
    )
  }
}
export class Several {
  readonly #ranges: readonly Range[]
  constructor(ranges: readonly Range[]) {
    this.#ranges = ranges
  }
  get ranges(): readonly Range[] {
    return this.#ranges
  }
}
export interface Filled {
  readonly rows: number
  readonly columns: number
  readonly values: readonly Scalar[]
  readonly rest: Scalar
}
export interface Each {
  readonly rows: number
  readonly columns: number
  readonly values: readonly Value[]
}
const isBounded = (value: Scalar): boolean => typeof value !== 'number' || value - value === 0
export class Block {
  readonly rows: number
  readonly columns: number
  readonly #filled: Filled
  #isFinite: boolean | undefined
  readonly source: Range | undefined
  readonly each: Each | undefined
  constructor(
    rows: number,
    columns: number,
    values: readonly Scalar[],
    filled?: { readonly rows: number; readonly columns: number; readonly rest: Scalar },
    source?: Range,
    each?: Each,
  ) {
    this.each = each
    this.source = source
    this.rows = rows
    this.columns = columns
    const whole = filled === undefined || (filled.rows >= rows && filled.columns >= columns)
    this.#filled = {
      rows: filled?.rows ?? rows,
      columns: filled?.columns ?? columns,
      rest: whole ? null : filled.rest,
      values,
    }
  }
  get filled(): Filled {
    return this.#filled
  }
  get isKnownFinite(): boolean {
    return this.#isFinite === true
  }
  get isFinite(): boolean {
    return (this.#isFinite ??= this.#filled.values.every(isBounded) && isBounded(this.#filled.rest))
  }
  withEach(each: Each): Block {
    return new Block(this.rows, this.columns, this.#filled.values, this.#filled, this.source, each)
  }
  at(row: number, column: number): Scalar {
    const { rows, columns, values, rest } = this.#filled
    return row < rows && column < columns ? (values[row * columns + column] ?? null) : rest
  }
  get values(): readonly Scalar[] {
    const { rows, columns, values } = this.#filled
    if (rows === this.rows && columns === this.columns) return values
    const all: Scalar[] = []
    for (let r = 0; r < this.rows; r++) for (let c = 0; c < this.columns; c++) all.push(this.at(r, c))
    return all
  }
}
export interface StackedLambda {
  readonly called: string
  readonly lambda: Lambda
}
export class Lambda {
  readonly several: readonly StackedLambda[] | undefined
  readonly least: number
  readonly most: number
  readonly #run: (inputs: readonly Value[]) => Value
  constructor(
    least: number,
    most: number,
    run: (inputs: readonly Value[]) => Value,
    several?: readonly StackedLambda[],
  ) {
    this.several = several
    this.least = least
    this.most = most
    this.#run = run
  }
  readonly run = (inputs: readonly Value[]): Value =>
    inputs.length < this.least || inputs.length > this.most ? failures.value : this.#run(inputs)
}
export class LeftOut {
  readonly #why = 'nothing stands between two commas'
  get why(): string {
    return this.#why
  }
}
export type Value = Scalar | Range | Several | Block | Lambda | LeftOut
export const rangesIn = (values: readonly Value[]): readonly Range[] =>
  values.flatMap((v) => (v instanceof Range ? [v] : v instanceof Several ? v.ranges : []))

export const failures = {
  null: { error: '#NULL!' },
  zero: { error: '#DIV/0!' },
  value: { error: '#VALUE!' },
  reference: { error: '#REF!' },
  name: { error: '#NAME?' },
  number: { error: '#NUM!' },
  missing: { error: '#N/A' },
  spill: { error: '#SPILL!' },
  calculation: { error: '#CALC!' },
} as const
export const failed = (value: Value) => typeof value === 'object' && value !== null && 'error' in value
export const isFailure = (value: Scalar) => typeof value === 'object' && value !== null
export const codeOf = (value: Scalar): ErrorCode | undefined =>
  typeof value === 'object' && value !== null ? value.error : undefined
