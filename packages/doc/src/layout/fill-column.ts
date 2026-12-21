import type { PlacedStrip, RowStrip, Strip } from './strips.ts'
import { feetPlaced, halvesOf, heightNeeded, type Feet, type Foot, type NoteArea } from './note-area.ts'
import type { StripSource } from './strip-source.ts'

export interface Queue { readonly strips: StripSource; readonly at: number; readonly rest: Strip | undefined; readonly feet: readonly Foot[] }
export interface Filled { readonly placed: readonly PlacedStrip[]; readonly height: number; readonly feet: Feet | undefined; readonly queue: Queue; readonly ended: 'page' | 'column' | undefined }
export interface Column extends Filled { readonly looked: number }
interface Held { readonly strip: Strip; readonly y: number; readonly at: number; readonly notes: readonly string[]; readonly repeated: boolean; readonly height: number }

const peek = (queue: Queue): Strip | undefined => queue.rest ?? queue.strips.get(queue.at)
export const hasText = (queue: Queue): boolean => peek(queue) !== undefined
export const isEmpty = (queue: Queue): boolean => !hasText(queue) && queue.feet.length === 0
const headersBefore = (strip: Strip | undefined): readonly RowStrip[] => (strip?.kind === 'row' && strip.index >= strip.table.headers.length ? strip.table.headers : [])

export function fillColumn(start: Queue, room: number, area: NoteArea, top: { readonly fresh: boolean; readonly gap: boolean }): Column {
  const held: Held[] = [], split: StripSource['split'] = (strip, high) => start.strips.split(strip, high)
  let queue = start, looked = start.at + 1, y = 0, ended: Filled['ended'], continues = true, notes: readonly string[] = []
  const hold = (one: Held): void => { held.push(one); if (one.notes.length > 0) notes = [...notes, ...one.notes] }
  if (top.fresh) for (const header of headersBefore(peek(queue))) { if (header.height * 2 > room) break; hold({ strip: header, y, at: queue.at, notes: [], repeated: true, height: header.height }); y += header.height }
  const result = (brokeKeep = false): Column => {
    const { feet, left } = feetPlaced(area, { carried: start.feet, notes }, { room: room - y, alone: held.length === 0 && top.fresh, split })
    return { placed: held.map(({ strip, y: at, repeated }, index) => ({ strip, x: 0, y: at, ...(repeated ? { repeated } : {}), ...(brokeKeep && index === held.length - 1 ? { brokeKeep: true } : {}) })), height: y, feet, queue: { ...queue, feet: left }, ended, looked }
  }
  while (continues) {
    const strip = peek(queue)
    looked = Math.max(looked, queue.at + 1)
    if (strip === undefined) return result()
    const own = held.some((h) => !h.repeated), first = !own && top.fresh
    if (strip.starts && (own || !top.fresh) && queue.rest === undefined) { ended = 'page'; return result() }
    const gap = first && !top.gap && !strip.starts ? 0 : strip.before, fits = y + gap + strip.height <= room + 0.05, goesOn = strip.notes.length > 0 || held.at(-1)?.strip.glued === true, taken = heightNeeded(area, { carried: start.feet, notes: strip.notes.length === 0 ? notes : [...notes, ...strip.notes] }, goesOn)
    if (y + gap + strip.height + taken <= room + 0.05 || (first && (strip.kind === 'text' || strip.whole))) {
      hold({ strip, y: y + gap, at: queue.at, notes: strip.notes, repeated: false, height: gap + strip.height })
      y += gap + strip.height
      queue = queue.rest === undefined ? { ...queue, at: queue.at + 1 } : { ...queue, at: queue.at + 1, rest: undefined }
      if (strip.ends !== undefined) { ({ ends: ended } = strip); return result() }
      continue
    }
    const halves = halvesOf(strip, room - y - gap - taken, split) ?? (first && !fits ? halvesOf(strip, room - y - gap, split) : undefined)
    if (halves !== undefined) {
      hold({ strip: halves[0], y: y + gap, at: queue.at, notes: halves[0].notes, repeated: false, height: gap + halves[0].height })
      y += gap + halves[0].height
      queue = { ...queue, rest: halves[1] }
      return result()
    }
    if (first) {
      hold({ strip, y: y + gap, at: queue.at, notes: strip.notes, repeated: false, height: gap + strip.height })
      y += gap + strip.height
      queue = { ...queue, at: queue.at + 1, rest: undefined }
      return result()
    }
    continues = false
  }
  let cut = held.length
  while (cut > 0 && held[cut - 1]?.strip.glued === true && held[cut - 1]?.repeated === false) cut--
  const before = held[cut - 1]
  if (cut === held.length) return result()
  if (top.fresh && (before === undefined || before.repeated)) return result(true)
  const back = held[cut]
  held.splice(cut)
  notes = held.flatMap((h) => h.notes)
  if (back !== undefined) queue = { ...queue, at: back.at, rest: back.at === start.at ? start.rest : undefined }
  y = before === undefined ? 0 : before.y + before.strip.height
  return result()
}
