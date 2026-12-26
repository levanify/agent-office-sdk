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
