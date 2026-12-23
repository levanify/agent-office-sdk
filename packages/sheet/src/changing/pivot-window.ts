import { z } from 'zod'
import type { ColumnKey } from '../model/ids.ts'
import { timelineUnits, type TimelineUnit } from '../model/sheet-parts.ts'
import { daysInMonth } from '../values/dates.ts'
import { words } from './lasting.ts'

export const calendarDate = z.string().date()
export const windowOfDates = z.strictObject({
  field: z.string().min(1).max(255),
  from: calendarDate,
  through: calendarDate,
  granularity: z.enum(timelineUnits).optional().describe('Include both entire periods. Default day'),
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

export function selectedWindow(column: ColumnKey, { from, through, granularity }: z.infer<typeof windowOfDates>) {
  if (granularity === undefined) return { column, from: words(from), through: words(through) }
  return {
    column,
    granularity,
    from: words(periodOf(from, granularity).from),
    through: words(periodOf(through, granularity).through),
  }
}
