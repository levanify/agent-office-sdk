import { isLastOfMonth, serialOn, yearIsLong, type Day } from './calendar.ts'

export type Basis = 0 | 1 | 2 | 3 | 4
const bases = [0, 1, 2, 3, 4] as const
export const basisFrom = (said: number | undefined): Basis | undefined => said === undefined ? 0 : bases.find((b) => b === Math.trunc(said))

export const days30 = (from: Day, fromDay: number, to: Day, toDay: number): number => (to.year - from.year) * 360 + (to.month - from.month) * 30 + toDay - fromDay
const isEndOfFebruary = (day: Day): boolean => day.month === 2 && isLastOfMonth(day)
export function daysAmerican(from: Day, to: Day): number {
  const winter = isEndOfFebruary(from), start = winter ? 30 : Math.min(from.day, 30)
  return days30(from, start, to, winter && isEndOfFebruary(to) || to.day === 31 && from.day >= 30 ? 30 : to.day)
}
export const daysEuropean = (from: Day, to: Day): number => days30(from, Math.min(from.day, 30), to, Math.min(to.day, 30))
export function daysBetween(from: Day, to: Day, basis: Basis): number {
  return basis === 0 ? daysAmerican(from, to) : basis === 4 ? daysEuropean(from, to) : to.serial - from.serial
}
const leapDayWithin = (from: Day, to: Day, year: number): boolean => yearIsLong(year) && from.serial < serialOn(year, 3, 1) && to.serial >= serialOn(year, 3, 1)
function averageYear(from: Day, to: Day): number {
  const within = to.year === from.year || to.year === from.year + 1 && (from.month > to.month || from.month === to.month && from.day >= to.day)
  if (!within) return (serialOn(to.year + 1, 1, 1) - serialOn(from.year, 1, 1)) / (to.year - from.year + 1)
  const long = from.year === to.year ? yearIsLong(from.year) : leapDayWithin(from, to, from.year) || leapDayWithin(from, to, to.year) || to.month === 2 && to.day === 29
  return long ? 366 : 365
}
export function yearLength(from: Day, to: Day, basis: Basis): number {
  return basis === 1 ? averageYear(from, to) : basis === 3 ? 365 : 360
}
export function yearFraction(one: Day, other: Day, basis: Basis): number {
  const [from, to] = one.serial <= other.serial ? [one, other] : [other, one]
  if (from.serial === to.serial) return 0
  return daysBetween(from, to, basis) / yearLength(from, to, basis)
}
