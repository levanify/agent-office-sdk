import type { StripSource } from './strip-source.ts'
import { placedDown, type PlacedStrip, type Strip } from './strips.ts'

export interface Foot { readonly strip: Strip; readonly after: number }
export interface Feet { readonly placed: readonly PlacedStrip[]; readonly height: number; readonly separator: number; readonly continued: boolean }
export interface NoteArea { readonly feetOf: (note: string) => readonly Foot[]; readonly separator: (continued: boolean) => number }
export interface FeetAsked { readonly carried: readonly Foot[]; readonly notes: readonly string[] }
interface FeetSeat { readonly room: number; readonly alone: boolean; readonly split: StripSource['split'] }

export const sameFeet = (a: readonly Foot[], b: readonly Foot[]): boolean => a === b || (a.length === b.length && a.every((f, i) => f.strip === b[i]?.strip && f.after === b[i].after))
const tallness = (feet: readonly Foot[]): number => feet.reduce((sum, { strip, after }) => sum + strip.before + strip.height + after, 0) - (feet.at(-1)?.after ?? 0)
const beginning = (feet: readonly Foot[]): readonly Foot[] => { const last = feet.findIndex((f) => !f.strip.glued); return last < 0 ? feet : feet.slice(0, last + 1) }
export const halvesOf = (strip: Strip, room: number, split: StripSource['split']): readonly [Strip, Strip] | undefined => (strip.kind === 'row' && strip.index >= strip.table.headers.length ? split(strip, room) : undefined)

export function heightNeeded({ feetOf, separator }: NoteArea, { carried, notes }: FeetAsked, lastMayGoOn: boolean): number {
  if (carried.length === 0 && notes.length === 0) return 0
  const all = notes.map(feetOf).filter((f) => f.length > 0), last = all.at(-1), needed = [...carried, ...(lastMayGoOn && last !== undefined ? [...all.slice(0, -1).flat(), ...beginning(last)] : all.flat())]
  return needed.length === 0 ? 0 : separator(carried.length > 0) + tallness(needed)
}
export function feetPlaced({ feetOf, separator }: NoteArea, { carried, notes }: FeetAsked, { room, alone, split }: FeetSeat): { readonly feet: Feet | undefined; readonly left: readonly Foot[] } {
  const all = carried.length === 0 && notes.length === 0 ? carried : [...carried, ...notes.flatMap(feetOf)], continued = carried.length > 0
  if (all.length === 0) return { feet: undefined, left: all }
  const above = separator(continued), last = all.at(-1)?.after ?? 0, whole = above + tallness(all)
  const result = (strips: readonly Strip[], height: number, left: readonly Foot[]): { readonly feet: Feet | undefined; readonly left: readonly Foot[] } => ({ feet: strips.length === 0 ? undefined : { placed: placedWithGaps(strips, all), height, separator: above, continued }, left })
  if (whole <= room + 0.05) return result(all.map((f) => f.strip), Math.max(whole, Math.min(whole + last, room)), [])
  let count = 0, end = above, y = above
  for (const { strip, after } of all) { if (y + strip.before + strip.height > room + 0.05) break; count++; end = y + strip.before + strip.height; y = end + after }
  const next = all[count], halves = next === undefined ? undefined : halvesOf(next.strip, room - y - next.strip.before, split)
  if (next !== undefined && halves !== undefined) return result([...all.slice(0, count).map((f) => f.strip), halves[0]], y + halves[0].before + halves[0].height, [{ strip: halves[1], after: next.after }, ...all.slice(count + 1)])
  let cut = count
  while (cut > 0 && all[cut - 1]?.strip.glued === true) cut--
  const kept = all.slice(0, cut > 0 ? cut : count === 0 && alone ? 1 : count)
  return result(kept.map((f) => f.strip), kept.length === count ? end : above + tallness(kept), all.slice(kept.length))
}
function placedWithGaps(strips: readonly Strip[], feet: readonly Foot[]): readonly PlacedStrip[] {
  let gaps = 0
  return placedDown(strips).placed.map((p, i) => { const y = p.y + gaps; gaps += feet[i]?.after ?? 0; return { ...p, y } })
}
