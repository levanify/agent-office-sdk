import type { ErrorValue } from '../model/cell.ts'
import { dayOf, daysInMonth, lastSerial, serialFor, type CalendarDay } from './dates.ts'
import type { Desk } from './desk.ts'
import { firstSerial } from './typed-number.ts'
import { failures } from './value.ts'

export interface Day extends CalendarDay {
  readonly serial: number
  readonly length: number
}
export const monthLength = (year: number, month: number): number =>
  year === 1900 && month === 2 ? 29 : daysInMonth(year, month)
export function dayFrom(serial: number): Day | undefined {
  const found = dayOf(serial)
  return found === undefined
    ? undefined
    : { ...found, serial: Math.floor(serial), length: monthLength(found.year, found.month) }
}
export const dayGiven = (desk: Desk, serial: number): Day | ErrorValue =>
  (serial < 0 ? undefined : dayFrom(Math.floor(serial) + firstSerial(desk.date1904))) ?? failures.number
export const shownDay = (desk: Desk, serial: number | undefined): number | ErrorValue =>
  serial === undefined || serial < firstSerial(desk.date1904) || serial > lastSerial
    ? failures.number
    : serial - firstSerial(desk.date1904)
export const isLastOfMonth = (day: Day): boolean => day.day === day.length
export const yearIsLong = (year: number): boolean => monthLength(year, 2) === 29
export const serialOn = (year: number, month: number, day: number): number =>
  serialFor(year, month, day) ?? (year * 12 + month <= 1900 * 12 + 1 ? -1 : lastSerial + 1)
export function monthsLater(from: Day, months: number, day: number | 'last'): number | undefined {
  const count = from.year * 12 + from.month - 1 + months,
    year = Math.floor(count / 12),
    month = count - year * 12 + 1,
    length = year === 1900 && month === 2 ? 28 : monthLength(year, month)
  return serialFor(year, month, day === 'last' ? length : Math.min(day, length))
}
