import { formatNumber } from '@office/draw'
import { serialFor } from '../values/dates.ts'

export function printedAt(now: string): { readonly date: string; readonly time: string } {
  const [year = 0, month = 0, day = 0, hour = 0, minute = 0] = (now.match(/\d+/g) ?? []).map(Number)
  return {
    date: formatNumber(serialFor(year, month, day) ?? 0, 'm/d/yyyy').text,
    time: formatNumber((hour * 60 + minute) / 1440, 'h:mm AM/PM').text,
  }
}
