import type { Scalar } from '../model/cell.ts'

export const answers = { settled: 0, waits: 1, unsettled: 2, later: 3, grown: 4 } as const
export const rounds = (found: boolean | 'waits' | undefined): number => (found === 'waits' ? 2 : Number(found === true))
export type Answer = keyof typeof answers
export interface CellAt {
  readonly sheet: number
  readonly row: number
  readonly column: number
}
export interface ChangedCell extends CellAt {
  readonly value: Scalar
}
export interface Listeners {
  readonly waits: () => never
  readonly answer: (at: CellAt) => Answer
  readonly goRound: (cells: readonly CellAt[]) => boolean | 'waits'
  readonly circleStands?: (cells: readonly CellAt[]) => void
  readonly circleSolved?: (cells: readonly CellAt[], rounds: number, residual: number) => void
}

export const columnBits = 65_536
export function placeIn(numbers: Uint32Array, at: number): CellAt {
  const high = numbers[at + 1] ?? 0
  return { row: numbers[at] ?? 0, sheet: Math.floor(high / columnBits), column: high % columnBits }
}
export function changedIn(
  buffer: ArrayBufferLike,
  at: number,
  count: number,
  valueOf: (tag: number, bits: number) => Scalar,
): readonly ChangedCell[] {
  const whole = new Uint32Array(buffer, at, count * 2).slice(),
    numbers = new Float64Array(whole.buffer)
  return Array.from({ length: count / 3 }, (_, i) => {
    const tag = whole[i * 6 + 2] ?? 0
    return {
      ...placeIn(whole, i * 6),
      value: tag === 1 ? (numbers[i * 3 + 2] ?? 0) : valueOf(tag, whole[i * 6 + 4] ?? 0),
    }
  })
}
