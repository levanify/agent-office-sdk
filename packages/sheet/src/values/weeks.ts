import { dayFrom, serialOn } from './calendar.ts'

export const firstDays: ReadonlyMap<number, number> = new Map([[1, 1], [2, 2], [3, 2], [11, 2], [12, 3], [13, 4], [14, 5], [15, 6], [16, 7], [17, 1]])
export const daysSince = (serial: number, firstDay: number): number => (((serial - firstDay) % 7) + 7) % 7
export function isoWeek(serial: number): number {
  const thursday = serial - daysSince(serial, 2) + 3, year = dayFrom(Math.max(thursday, 0))?.year ?? 9999
  return thursday < 0 ? 52 : Math.floor((thursday - serialOn(year, 1, 1)) / 7) + 1
}
