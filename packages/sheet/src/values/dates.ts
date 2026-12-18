import { calendarOf } from '@office/draw'
import { firstSerial, serialOf } from './typed-number.ts'

export const lastSerial = 2_958_465
export interface CalendarDay { readonly year: number; readonly month: number; readonly day: number; readonly weekday: number }
export function dayOf(serial: number, date1904 = false): CalendarDay | undefined {
  const whole = Math.floor(serial) + firstSerial(date1904)
  return whole < 0 || whole > lastSerial ? undefined : calendarOf(whole, false)
}
export function serialFor(year: number, month: number, day: number, date1904 = false): number | undefined {
  const serial = serialOf(Math.trunc(year), Math.trunc(month), 1) + Math.trunc(day) - 1
  return serial < firstSerial(date1904) || serial > lastSerial ? undefined : serial - firstSerial(date1904)
}
export const daysInMonth = (year: number, month: number): number => new Date(Date.UTC(2000 + ((year % 400) + 400) % 400, month, 0)).getUTCDate()
