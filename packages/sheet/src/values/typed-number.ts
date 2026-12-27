const months = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'] as const
const day = 86_400_000,
  longestMoment = 200,
  couldBe = /^[\s($£+\-.\d]|^\s*(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)/i
export const firstSerial = (date1904: boolean): number => (date1904 ? 1462 : 0)

export function serialOf(year: number, month: number, date: number): number {
  const utc = new Date(0)
  utc.setUTCFullYear(year, month - 1, date)
  const serial = Math.round(utc.getTime() / day) + 25_569
  return serial <= 60 ? serial - 1 : serial
}
const fullYear = (year: string): number =>
  year.length > 2 ? Number(year) : Number(year) + (Number(year) < 30 ? 2000 : 1900)
function dateIn(text: string, thisYear: number | undefined): number | undefined {
  const inMonth = (year: number, month: number, date: number): number | undefined => {
    const length = new Date(Date.UTC(2000 + (year % 400), month, 0)).getUTCDate()
    return month < 1 ||
      month > 12 ||
      date < 1 ||
      (date > length && !(year === 1900 && month === 2 && date === 29)) ||
      year < 1900 ||
      year > 9999
      ? undefined
      : year === 1900 && month === 2 && date === 29
        ? 60
        : serialOf(year, month, date)
  }
  const named = (name: string): number => months.findIndex((m) => name.toLowerCase().startsWith(m)) + 1
  let m = /^(\d{1,2})[/-](\d{1,2})[/-](\d{4}|\d{2})$/.exec(text)
  if (m !== null) return inMonth(fullYear(m[3] ?? ''), Number(m[1]), Number(m[2]))
  m = /^(\d{4})[/-](\d{1,2})[/-](\d{1,2})$/.exec(text)
  if (m !== null) return inMonth(Number(m[1]), Number(m[2]), Number(m[3]))
  m = /^(\d{4})[- ]([a-z]{3,9})[- ](\d{1,2})$/i.exec(text)
  if (m !== null) return wholeMonth(m[2]) ? inMonth(Number(m[1]), named(m[2] ?? ''), Number(m[3])) : undefined
  m = /^(\d{1,2})[- ]?([a-z]{3,9})(?:[- ,]*(\d{4}|\d{2}))?$/i.exec(text)
  const year = (said: string | undefined): number | undefined => (said === undefined ? thisYear : fullYear(said))
  if (m !== null) {
    const y = year(m[3])
    return y === undefined || !wholeMonth(m[2]) ? undefined : inMonth(y, named(m[2] ?? ''), Number(m[1]))
  }
  m = /^([a-z]{3,9})[- ]?(\d{1,2})(?:[- ,]+(\d{4}|\d{2}))?$/i.exec(text)
  if (m !== null) {
    const month = named(m[1] ?? ''),
      second = Number(m[2]),
      onlyYear = m[3] === undefined && second > 31,
      y = onlyYear ? fullYear(m[2] ?? '') : year(m[3])
    return y === undefined || !wholeMonth(m[1]) ? undefined : inMonth(y, month, onlyYear ? 1 : second)
  }
  m = /^([a-z]{3,9})[- ,]*(\d{4})$/i.exec(text)
  if (m !== null) return wholeMonth(m[1]) ? inMonth(Number(m[2]), named(m[1] ?? ''), 1) : undefined
  m = /^(\d{1,2})\/(\d{1,2})$/.exec(text)
  return m === null || thisYear === undefined ? undefined : inMonth(thisYear, Number(m[1]), Number(m[2]))
}
const names =
  /^(jan(uary)?|feb(ruary)?|mar(ch)?|apr(il)?|may|june?|july?|aug(ust)?|sep(t(ember)?)?|oct(ober)?|nov(ember)?|dec(ember)?)$/i
const wholeMonth = (name: string | undefined): boolean => names.test(name ?? '')
function timeIn(text: string): number | undefined {
  const m =
    /^(\d{1,4}):(\d{1,2})(?::(\d{1,2}(?:\.\d+)?))?(?:\s*([ap])m?)?$/i.exec(text) ??
    /^(\d{1,2})()()\s*([ap])m$/i.exec(text)
  if (m === null) return undefined
  const half = m[4]?.toLowerCase(),
    hours = Number(m[1]),
    minutes = Number(m[2] ?? 0),
    seconds = Number(m[3] === undefined || m[3] === '' ? 0 : m[3])
  if (minutes > 59 || seconds >= 60 || (half !== undefined && (hours < 1 || hours > 12))) return undefined
  return (
    ((half === undefined ? hours : (hours % 12) + (half === 'p' ? 12 : 0)) * 3600 + minutes * 60 + seconds) / 86_400
  )
}
export function numberIn(
  text: string,
  options: {
    readonly currencyRegion?: 'US' | 'GB'
    readonly date1904?: boolean
    readonly year?: number | undefined
  } = {},
): number | undefined {
  if (!couldBe.test(text)) return undefined
  const trimmed = text.trim(),
    m =
      /^(\()?\s*(?:([+-])\s*)?(?:([$£])\s*)?([+-])?((?=[\d.])(?:\d{1,3}(?:,\d{3})+|\d+)?(?:\.\d*)?(?:e[+-]?\d+)?)\s*(?:(%)\s*)?(\))?$/i.exec(
        trimmed,
      )
  if (m?.[3] !== undefined && m[3] !== (options.currencyRegion === 'GB' ? '£' : '$')) return undefined
  const digits = m?.[5] ?? ''
  if (
    m !== null &&
    /\d/.test(digits) &&
    !/^e/i.test(digits) &&
    (m[1] === undefined) === (m[7] === undefined) &&
    !(m[2] !== undefined && m[4] !== undefined)
  ) {
    const size = Number(digits.replaceAll(',', '')),
      minus = m[1] !== undefined || m[2] === '-' || m[4] === '-'
    if (!Number.isFinite(size)) return undefined
    return (minus ? -size : size) / (m[6] === undefined ? 1 : 100)
  }
  const parts = /^([+-])?\s*(\d+) (\d+)\/(\d+)$/.exec(trimmed),
    below = Number(parts?.[4] ?? 0)
  if (parts !== null)
    return below === 0 ? undefined : (parts[1] === '-' ? -1 : 1) * (Number(parts[2]) + Number(parts[3]) / below)
  return momentIn(trimmed, options)
}
function partsOf(
  trimmed: string,
  year: number | undefined,
): { readonly date: number | undefined; readonly time: number } | undefined {
  if (trimmed.length > longestMoment) return undefined
  const time = timeIn(trimmed)
  if (time !== undefined) return { date: undefined, time }
  const parts = /^(.*\S)\s+(\d{1,2}:\d{2}.*)$/.exec(trimmed),
    date = dateIn(parts?.[1] ?? trimmed, year),
    clock = parts === null ? 0 : timeIn(parts[2] ?? '')
  return date === undefined || clock === undefined ? undefined : { date, time: clock }
}
export function clockIn(trimmed: string, year: number | undefined): number | undefined {
  const parsed = partsOf(trimmed, year)
  return parsed === undefined ? undefined : parsed.time % 1
}
export function momentIn(
  trimmed: string,
  options: { readonly date1904?: boolean; readonly year?: number | undefined } = {},
): number | undefined {
  const parsed = partsOf(trimmed, options.year)
  if (parsed === undefined) return undefined
  return parsed.date === undefined ? parsed.time : parsed.date - firstSerial(options.date1904 ?? false) + parsed.time
}
