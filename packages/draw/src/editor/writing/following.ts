import { samePlace, type Slice, type Spot, type Stretch } from '../states/writing.ts'
import { textBetween, type WrittenText } from './written-text.ts'

function changedPart(before: string, after: string): Slice {
  const least = Math.min(before.length, after.length)
  let same = 0, tail = 0
  while (same < least && before.charCodeAt(same) === after.charCodeAt(same)) same++
  while (tail < least - same && before.charCodeAt(before.length - 1 - tail) === after.charCodeAt(after.length - 1 - tail)) tail++
  return { from: same, to: before.length - tail }
}
export function shifted(before: string, after: string, at: number): number {
  if (before === after) return at
  const { from, to } = changedPart(before, after), longer = after.length - before.length
  return at <= from ? at : at >= to ? at + longer : to + longer
}
export function fits(before: string, after: string, { from, to }: Slice): boolean { const theirs = changedPart(before, after); return theirs.to <= from || theirs.from >= to }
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
export function stillThere(before: WrittenText, { from, to }: Stretch): (now: WrittenText) => Stretch | undefined {
  const words = textBetween(before, from, to), start = remember(before, from), end = remember(before, to)
  return (now) => {
    if (now.textOf(from.block) === undefined || now.textOf(to.block) === undefined) return undefined
    const first = followed(now, start), over = { from: first, to: samePlace(from, to) ? first : followed(now, end) }
    return textBetween(now, over.from, over.to) === words ? over : undefined
  }
}
