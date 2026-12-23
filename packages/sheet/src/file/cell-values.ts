import { errorCodes, type ErrorValue, type Typed } from '../model/cell.ts'

export const errorIn = (text: string): ErrorValue => ({ error: errorCodes.find((code) => code === text) ?? '#VALUE!' })

const isoDate = /^(\d{4})-(\d\d)-(\d\d)(?:T(\d\d):(\d\d)(?::(\d\d(?:\.\d+)?))?)?Z?$/,
  isoTime = /^T?(\d\d):(\d\d)(?::(\d\d(?:\.\d+)?))?Z?$/
export function dayNumber(year: number, month: number, day: number, date1904: boolean): number {
  const days = Math.round((Date.UTC(year, month - 1, day) - Date.UTC(1899, 11, 31)) / 86_400_000)
  return date1904 ? days - 1461 : days >= 60 ? days + 1 : days
}
export function numberInDate(text: string, date1904: boolean): number | undefined {
  const share = (h: string | undefined, m: string | undefined, s: string | undefined): number =>
    (Number(h ?? 0) * 3600 + Number(m ?? 0) * 60 + Number(s ?? 0)) / 86_400
  const d = isoDate.exec(text),
    t = isoTime.exec(text)
  if (d !== null) return dayNumber(Number(d[1]), Number(d[2]), Number(d[3]), date1904) + share(d[4], d[5], d[6])
  return t === null ? undefined : share(t[1], t[2], t[3])
}
const pictureOf = (value: Typed) =>
  typeof value === 'object' && value !== null && 'picture' in value ? value.picture : undefined
export const sameScalar = (a: Typed, b: Typed): boolean =>
  a === b ||
  (typeof a === 'object' &&
    typeof b === 'object' &&
    a !== null &&
    b !== null &&
    a.error === b.error &&
    pictureOf(a)?.part === pictureOf(b)?.part &&
    pictureOf(a)?.about === pictureOf(b)?.about)
