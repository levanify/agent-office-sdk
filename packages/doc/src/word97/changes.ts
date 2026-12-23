import { Stream } from './stream.ts'

export interface Setting {
  readonly code: number
  readonly value: Stream
}
export type Settings = readonly Setting[]
const sizes = [1, 1, 2, 4, 2, 2, 0, 3] as const
const tableShape = 0xd608,
  tabs = 0xc615
export const codes = { tableShape, tabs, farAway: 0x6646, farAwayToo: 0x6645 } as const
export function* settingsIn(part: Stream): Generator<Setting> {
  let at = 0
  while (at + 2 <= part.length) {
    const code = part.word(at),
      fixed = sizes[code >> 13] ?? 0
    at += 2
    let size: number = fixed
    if (fixed === 0) {
      if (code === tableShape) {
        if (!part.holds(at, 2)) return
        size = part.word(at) - 1
        at += 2
      } else {
        if (!part.holds(at, 1)) return
        size = part.byte(at)
        at += 1
        if (code === tabs && size === 255) {
          if (!part.holds(at, 1)) return
          const removed = part.byte(at),
            added = at + 1 + 4 * removed
          if (!part.holds(added, 1)) return
          size = 2 + 4 * removed + 3 * part.byte(added)
        }
      }
    }
    if (!part.holds(at, size)) return
    yield { code, value: part.part(at, size) }
    at += size
  }
}
