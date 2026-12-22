import { calendarOf, formatNumber, lower } from '@office/draw'
import type { Scalar } from '../model/cell.ts'
import type { FormatRule } from '../model/sheet-parts.ts'
import { compare } from '../values/comparing.ts'
import type { RuleValues } from './rule-values.ts'

export type Ask = (formula: number) => Scalar | undefined
export interface Today {
  readonly serial: number | undefined
  readonly date1904: boolean
}
const textOf = (value: Scalar): string =>
  value === null ? '' : typeof value === 'object' ? value.error : formatNumber(value, 'General').text
const yes = (value: Scalar | undefined): boolean | undefined =>
  value === undefined ? undefined : typeof value === 'number' ? value !== 0 : value === true

export function holds(
  rule: FormatRule,
  value: Scalar,
  values: () => RuleValues,
  ask: Ask,
  today: Today,
): boolean | undefined {
  const isError = typeof value === 'object' && value !== null,
    number = typeof value === 'number' ? value : undefined,
    text = textOf(value),
    part = rule.text ?? ''
  switch (rule.kind) {
    case 'expression':
      return yes(ask(0))
    case 'cellIs':
      return isError ? false : comparison(rule.compare ?? 'equal', value, ask(0), () => ask(1))
    case 'containsErrors':
      return isError
    case 'notContainsErrors':
      return !isError
    case 'containsBlanks':
      return !isError && text.trim() === ''
    case 'notContainsBlanks':
      return isError || text.trim() !== ''
    case 'containsText':
      return !isError && part !== '' && lower(text).includes(lower(part))
    case 'notContainsText':
      return isError || !lower(text).includes(lower(part))
    case 'beginsWith':
      return !isError && part !== '' && lower(text).startsWith(lower(part))
    case 'endsWith':
      return !isError && part !== '' && lower(text).endsWith(lower(part))
    case 'duplicateValues':
      return values().times(value) > 1
    case 'uniqueValues':
      return values().times(value) === 1
    case 'top10': {
      const edge = values().edge(rule.rank ?? 10, rule.percent === true, rule.bottom === true)
      return number !== undefined && edge !== undefined && (rule.bottom === true ? number <= edge : number >= edge)
    }
    case 'aboveAverage': {
      const { average, spread } = values(),
        below = rule.below === true
      if (number === undefined || average === undefined) return false
      const edge = average + (below ? -1 : 1) * (rule.deviations ?? 0) * spread
      return (below ? number < edge : number > edge) || (rule.equalAverage === true && number === edge)
    }
    case 'timePeriod':
      return number === undefined ? false : inPeriod(Math.floor(number), rule.period ?? '', today)
    case 'colorScale':
    case 'dataBar':
    case 'iconSet':
      return number !== undefined
  }
}
function comparison(
  how: string,
  value: Scalar,
  first: Scalar | undefined,
  next: () => Scalar | undefined,
): boolean | undefined {
  if (first === undefined) return undefined
  if ((typeof first === 'object' && first !== null) || (typeof value === 'object' && value !== null)) return false
  const order = compare(value, first)
  switch (how) {
    case 'equal':
      return order === 0
    case 'notEqual':
      return order !== 0
    case 'greaterThan':
      return order > 0
    case 'lessThan':
      return order < 0
    case 'greaterThanOrEqual':
      return order >= 0
    case 'lessThanOrEqual':
      return order <= 0
    case 'between':
    case 'notBetween': {
      const second = next()
      if (second === undefined) return undefined
      if (typeof second === 'object' && second !== null) return false
      const low = compare(first, second) <= 0 ? first : second,
        high = low === first ? second : first,
        inside = compare(value, low) >= 0 && compare(value, high) <= 0
      return how === 'between' ? inside : !inside
    }
    default:
      return undefined
  }
}
function inPeriod(day: number, period: string, { serial, date1904 }: Today): boolean | undefined {
  if (serial === undefined) return undefined
  const now = Math.floor(serial),
    { weekday } = calendarOf(now, date1904)
  const month = (n: number): number => {
    const c = calendarOf(n, date1904)
    return c.year * 12 + c.month
  }
  const sunday = now - weekday,
    here = month(day),
    thisMonth = month(now)
  switch (period) {
    case 'today':
      return day === now
    case 'yesterday':
      return day === now - 1
    case 'tomorrow':
      return day === now + 1
    case 'last7Days':
      return day <= now && day > now - 7
    case 'thisWeek':
      return day >= sunday && day < sunday + 7
    case 'lastWeek':
      return day >= sunday - 7 && day < sunday
    case 'nextWeek':
      return day >= sunday + 7 && day < sunday + 14
    case 'thisMonth':
      return here === thisMonth
    case 'lastMonth':
      return here === thisMonth - 1
    case 'nextMonth':
      return here === thisMonth + 1
    default:
      return undefined
  }
}
