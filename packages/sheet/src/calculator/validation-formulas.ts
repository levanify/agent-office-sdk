import type { Formula, FormulaPart, Scalar } from '../model/cell.ts'
import type { InputRule } from '../model/sheet-parts.ts'
import { joinedText } from './formula-text.ts'
export type Verdict = 'fits' | 'breaks' | 'unknown'
export const put = (like: Formula, pieces: readonly (string | Formula)[]): Formula => ({
  ...like,
  kind: 'plain',
  parts: joinedText(
    pieces.flatMap((piece): readonly FormulaPart[] => (typeof piece === 'string' ? [piece] : piece.parts)),
  ),
})
export const asked = (list: Formula, value: string, matched: string): Formula =>
  put(list, [
    'IF(AND(ROWS(',
    list,
    ')>1,COLUMNS(',
    list,
    ')>1),SUM(IFERROR(--((',
    list,
    `)=${value}),0))>0,ISNUMBER(MATCH(${matched},`,
    list,
    ',0)))',
  ])
export const truth = (value: Scalar | undefined): Verdict =>
  value === undefined ? 'unknown' : value === true || (typeof value === 'number' && value !== 0) ? 'fits' : 'breaks'
export function within(rule: InputRule, value: number, first: number, second: number | undefined): boolean {
  switch (rule.compare) {
    case 'between':
      return second === undefined || (value >= Math.min(first, second) && value <= Math.max(first, second))
    case 'notBetween':
      return second === undefined || value < Math.min(first, second) || value > Math.max(first, second)
    case 'equal':
      return value === first
    case 'notEqual':
      return value !== first
    case 'lessThan':
      return value < first
    case 'lessThanOrEqual':
      return value <= first
    case 'greaterThan':
      return value > first
    case 'greaterThanOrEqual':
      return value >= first
  }
}
export const kinds = {
  none: 'a value',
  whole: 'a whole number',
  decimal: 'a number',
  list: 'one of the choices in the list',
  date: 'a date',
  time: 'a time',
  textLength: 'a text of the right length',
} as const
export const compares = {
  between: 'between',
  notBetween: 'not between',
  equal: 'equal to',
  notEqual: 'not equal to',
  lessThan: 'less than',
  lessThanOrEqual: 'at most',
  greaterThan: 'greater than',
  greaterThanOrEqual: 'at least',
} as const
