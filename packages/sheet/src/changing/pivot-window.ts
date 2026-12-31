import { Schema } from 'effect'
import { isCalendarDate, taking } from '@office/core'
import type { ColumnKey } from '../model/ids.ts'
import { timelineUnits, type TimelineUnit } from '../model/sheet-parts.ts'
import { daysInMonth } from '../values/dates.ts'
import { words } from './lasting.ts'

export const calendarDate = Schema.String.check(isCalendarDate)
export const windowOfDates = taking({
  field: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(255)),
  from: calendarDate,
  through: calendarDate,
  granularity: Schema.optional(
    Schema.Literals(timelineUnits).annotate({ description: 'Include both entire periods. Default day' }),
  ),
})

export function periodOf(date: string, unit: TimelineUnit) {
  if (unit === 'day') return { from: date, through: date }
  const year = date.slice(0, 4),
    month = Number(date.slice(5, 7))
  const span = unit === 'year' ? 12 : unit === 'quarter' ? 3 : 1
  const start = 1 + Math.floor((month - 1) / span) * span,
    end = start + span - 1
  const stamp = (m: number, d: number) => year + '-' + String(m).padStart(2, '0') + '-' + String(d).padStart(2, '0')
  return { from: stamp(start, 1), through: stamp(end, daysInMonth(Number(year), end)) }
}

export function selectedWindow(column: ColumnKey, { from, through, granularity }: typeof windowOfDates.Type) {
  if (granularity === undefined) return { column, from: words(from), through: words(through) }
  return {
    column,
    granularity,
    from: words(periodOf(from, granularity).from),
    through: words(periodOf(through, granularity).through),
  }
}
