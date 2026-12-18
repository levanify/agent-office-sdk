import { lastSerial } from './dates.ts'

export const secondsInDay = 86_400
export interface Clock { readonly hour: number; readonly minute: number; readonly second: number }
export function clockOf(serial: number): Clock | undefined {
  if (serial < 0 || serial >= lastSerial + 1) return undefined
  const seconds = Math.round((serial - Math.floor(serial)) * secondsInDay) % secondsInDay
  return { hour: Math.floor(seconds / 3600), minute: Math.floor(seconds / 60) % 60, second: seconds % 60 }
}
