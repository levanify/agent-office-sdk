import type { NoteRoom, Queue } from './fill-column.ts'
import type { FilledPage, LayoutMemory } from './layout-work.ts'
import type { Strip } from './strips.ts'

const most = 4
export function keptFill({ fills }: LayoutMemory, queue: Queue, how: string, room: NoteRoom, make: () => FilledPage): FilledPage {
  const { strips, at, rest } = queue, first = strips.get(at)
  if (first === undefined) return make()
  const notesIn = (all: readonly (Strip | undefined)[]): string => [rest, ...all].map((s) => (s === undefined || s.notes.length === 0 ? '' : s.notes.map((n) => room.heightOf([n])).join())).join('')
  const known = fills.get(first) ?? [], found = known.find((k) => k.how === how && k.rest === rest && k.strips.every((s, i) => s === strips.get(at + i)) && k.notes === notesIn(k.strips))
  if (found !== undefined) return { ...found.filled, looked: at + found.strips.length, queue: { strips, at: at + found.by, rest: found.filled.queue.rest } }
  const filled = make(), seen = Array.from({ length: filled.looked - at }, (_, i) => strips.get(at + i))
  fills.set(first, [{ how, rest, strips: seen, notes: notesIn(seen), filled, by: filled.queue.at - at }, ...known.slice(0, most - 1)])
  return filled
}
