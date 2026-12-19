import { lostNumber } from '../../model/lost-number.ts'

export interface Words { readonly from: number; readonly to: number }
const first = '\uFDD0', rest = '\uFDD1'
export const covered = (text: string, lost: readonly Words[], starts = 0): string => (lost.length === 0 ? text : text.replace(/[^]/g, (sign, i: number) => {
  const at = starts + i, over = lost.find((words) => at >= words.from && at < words.to)
  return over === undefined ? sign : at === over.from ? first : rest
}))
export const uncovered = (text: string): string => text.replaceAll(first, lostNumber).replaceAll(rest, '')
