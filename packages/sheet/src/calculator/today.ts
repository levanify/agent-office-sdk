import type { Calculation } from '../model/workbook.ts'
import { serialFor } from '../values/dates.ts'

export interface Moment {
  readonly serial: number
  readonly day: number
}
const wallClock = /^(\d{4})-(\d{2})-(\d{2})(?:[T ](\d{2}):(\d{2})(?::(\d{2}(?:\.\d+)?))?)?/
export function momentIn(text: string, date1904: boolean): Moment | undefined {
  const found = wallClock.exec(text)
  if (found === null) return undefined
  const [, year = '', month = '', date = '', hour = '0', minute = '0', second = '0'] = found,
    day = serialFor(Number(year), Number(month), Number(date), date1904)
  return day === undefined
    ? undefined
    : { day, serial: day + (Number(hour) * 3_600 + Number(minute) * 60 + Number(second)) / 86_400 }
}
export function momentSaid({ day, moment, date1904 }: Calculation): Moment | undefined {
  const said = day ?? moment
  return said === undefined ? undefined : momentIn(said, date1904)
}
