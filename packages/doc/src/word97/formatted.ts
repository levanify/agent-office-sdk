import { codes, type Setting, type Settings } from './changes.ts'
import type { OldFile } from './file-head.ts'
import type { OldText, TextPiece } from './pieces.ts'
import { NotAnOfficeFile } from '@office/ooxml'
import type { ReadingRoom } from './reading-room.ts'
import { plexIn, type Plex, type Stream } from './stream.ts'

const mostParagraphs = 250_000
export interface Formatted {
  readonly from: number
  readonly to: number
  readonly settings: Settings
  readonly style: number
}
type Look = Pick<Formatted, 'settings' | 'style'>
type Reading = (page: Stream, index: number, count: number, room: ReadingRoom) => Look
const plain = { settings: [], style: 0 } as const
const runOf: Reading = (page, index, count, room) => {
  const at = page.byte(4 * (count + 1) + index) * 2
  return at === 0 ? plain : { settings: room.settings(page.part(at + 1, page.byte(at))), style: 0 }
}
const paragraphOf: Reading = (page, index, count, room) => {
  const at = page.byte(4 * (count + 1) + 13 * index) * 2
  if (at === 0) return plain
  const short = page.byte(at),
    from = short === 0 ? at + 2 : at + 1,
    size = short === 0 ? page.byte(at + 1) * 2 : short * 2 - 1
  return size < 2 ? plain : { style: page.word(from), settings: room.settings(page.part(from + 2, size - 2)) }
}
class FarSettings {
  readonly #file: OldFile
  readonly #known = new Map<number, Settings>()
  constructor(file: OldFile) {
    this.#file = file
  }
  in(settings: Settings): Settings {
    if (!settings.some(isFar)) return settings
    return settings.flatMap((one) => {
      if (!isFar(one)) return [one]
      const found = this.#at(one.value.long(0))
      this.#file.room.steps(found.length)
      return found
    })
  }
  #at(at: number): Settings {
    const { data, room } = this.#file,
      known = this.#known.get(at)
    if (known !== undefined) return known
    const found =
      data.holds(at, 2) && data.holds(at + 2, data.word(at)) ? room.settings(data.part(at + 2, data.word(at))) : []
    this.#known.set(at, found)
    return found
  }
}
const isFar = ({ code }: Setting): boolean => code === codes.farAway || code === codes.farAwayToo
interface Stored extends Look {
  readonly from: number
  readonly to: number
}
function stored(file: OldFile, plex: Plex, read: Reading): readonly Stored[] {
  const out: Stored[] = [],
    seen = new Set<number>()
  for (let i = 0; i < plex.count; i++) {
    const number = plex.data(i).long(0) & 0x3fffff
    if (seen.has(number)) continue
    seen.add(number)
    const page = file.main.part(number * 512, 512),
      count = page.byte(511)
    if (4 * (count + 1) > 511) continue
    for (let j = 0; j < count; j++) {
      const from = page.long(4 * j),
        to = page.long(4 * j + 4)
      if (to > from) out.push({ from, to, ...read(page, j, count, file.room) })
    }
  }
  let end = 0
  return out
    .toSorted((a, b) => a.from - b.from)
    .filter(({ from, to }) => {
      if (from < end) return false
      end = to
      return true
    })
}
function firstAfter(all: readonly Stored[], at: number): number {
  let low = 0,
    high = all.length
  while (low < high) {
    const middle = (low + high) >> 1
    if ((all[middle]?.to ?? 0) <= at) low = middle + 1
    else high = middle
  }
  return low
}
function inText(room: ReadingRoom, all: readonly Stored[], pieces: readonly TextPiece[]): readonly Formatted[] {
  const out: Formatted[] = []
  for (const piece of pieces) {
    const end = piece.at + (piece.to - piece.from) * piece.width
    let next = piece.from
    const add = (from: number, to: number, look: Look): void => {
      if (to <= from) return
      room.steps(1 + piece.settings.length)
      const settings = piece.settings.length === 0 ? look.settings : [...look.settings, ...piece.settings]
      out.push({ from, to, style: look.style, settings })
    }
    for (let i = firstAfter(all, piece.at); i < all.length; i++) {
      const one = all[i]
      if (one === undefined || one.from >= end) break
      const from = Math.max(next, piece.from + Math.floor((one.from - piece.at) / piece.width)),
        to = Math.min(piece.to, piece.from + Math.ceil((one.to - piece.at) / piece.width))
      add(next, from, plain)
      add(from, to, one)
      next = Math.max(next, to)
    }
    add(next, piece.to, plain)
  }
  return out
}
export const runsIn = (file: OldFile, pieces: readonly TextPiece[]): readonly Formatted[] =>
  inText(file.room, stored(file, plexIn(file.table('runs'), 4), runOf), pieces)
export function paragraphsIn(
  file: OldFile,
  { text, pieces }: OldText,
  sectionEnds: ReadonlySet<number>,
): readonly Formatted[] {
  const looks = inText(file.room, stored(file, plexIn(file.table('paragraphs'), 4), paragraphOf), pieces),
    far = new FarSettings(file),
    out: Formatted[] = []
  let from = 0,
    look = 0
  for (let at = 0; at < text.length; at++) {
    const letter = text.charCodeAt(at)
    const ends = letter === 13 || letter === 7 || (letter === 12 && sectionEnds.has(at + 1)) || at === text.length - 1
    if (!ends) continue
    if (out.length === mostParagraphs)
      throw new NotAnOfficeFile('This Word 97–2003 file has more paragraphs than we read')
    while (look < looks.length - 1 && (looks[look]?.to ?? 0) <= at) look++
    const { settings, style } = looks[look] ?? plain
    out.push({ from, to: at + 1, style, settings: far.in(settings) })
    from = at + 1
  }
  return out
}
