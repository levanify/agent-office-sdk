import type { Spot } from '../states/writing.ts'
import type { WrittenText } from './written-text.ts'

export function shifted(before: string, after: string, at: number): number {
  if (before === after) return at
  const least = Math.min(before.length, after.length)
  let same = 0, tail = 0
  while (same < least && before.charCodeAt(same) === after.charCodeAt(same)) same++
  if (at <= same) return at
  while (tail < least - same && before.charCodeAt(before.length - 1 - tail) === after.charCodeAt(after.length - 1 - tail)) tail++
  return at >= before.length - tail ? at + after.length - before.length : after.length - tail
}
export interface Remembered { readonly spot: Spot; readonly text: string; readonly before: string | undefined; readonly after: string | undefined }
export const remember = (text: WrittenText, spot: Spot): Remembered => ({ spot, text: text.textOf(spot.block) ?? '', before: text.beside(spot.block, -1), after: text.beside(spot.block, 1) })
export function followed(text: WrittenText, { spot, text: was, before, after }: Remembered): Spot {
  const now = text.textOf(spot.block)
  if (now !== undefined) return now === was ? spot : { block: spot.block, at: shifted(was, now, spot.at) }
  const ahead = after === undefined ? undefined : text.textOf(after), behind = before === undefined ? undefined : text.textOf(before)
  if (before !== undefined && behind !== undefined) return { block: before, at: behind.length }
  if (after !== undefined && ahead !== undefined) return { block: after, at: 0 }
  return { block: text.ends(spot.block).first, at: 0 }
}
