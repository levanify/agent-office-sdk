import type { Formatted } from './formatted.ts'

export type FieldPart = 'begin' | 'separate' | 'end'
interface Open {
  readonly at: number
  readonly separate: number | undefined
}
const deepest = 100
const letters: ReadonlyMap<number, FieldPart> = new Map([
  [0x13, 'begin'],
  [0x14, 'separate'],
  [0x15, 'end'],
])
export function wholeFields(text: string, from: number, to: number): ReadonlyMap<number, FieldPart> {
  const out = new Map<number, FieldPart>(),
    open: Open[] = []
  for (let at = from; at < to; at++) {
    const part = letters.get(text.charCodeAt(at)),
      last = open.at(-1)
    if (part === 'begin') open.push({ at, separate: undefined })
    else if (part === 'separate' && last !== undefined)
      open[open.length - 1] = { at: last.at, separate: last.separate ?? at }
    else if (part === 'end' && last !== undefined) {
      open.pop()
      if (open.length >= deepest) continue
      out.set(last.at, 'begin')
      if (last.separate !== undefined) out.set(last.separate, 'separate')
      out.set(at, 'end')
    }
  }
  return out
}
export function firstOver(all: readonly Pick<Formatted, 'to'>[], at: number): number {
  let low = 0,
    high = all.length
  while (low < high) {
    const middle = (low + high) >> 1
    if ((all[middle]?.to ?? 0) <= at) low = middle + 1
    else high = middle
  }
  return low
}
