import type { ErrorValue } from '../model/cell.ts'
import { dayGiven, serialOn, yearIsLong } from './calendar.ts'
import type { Desk } from './desk.ts'
import { failures } from './value.ts'

export function daysToRun(desk: Desk, settled: number, matures: number): number | ErrorValue {
  const settlement = dayGiven(desk, settled), maturity = dayGiven(desk, matures)
  if ('error' in settlement) return settlement
  if ('error' in maturity) return maturity
  const days = maturity.serial - settlement.serial, { year, month, serial } = settlement, leapDay = serialOn(month > 2 ? year + 1 : year, 3, 1) - 1, hasLeapDay = yearIsLong(month > 2 ? year + 1 : year) && serial <= leapDay
  return days < 1 || days > (hasLeapDay ? 366 : 365) ? failures.number : days
}
