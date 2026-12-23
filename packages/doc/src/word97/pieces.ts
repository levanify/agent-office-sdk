import type { OldFile } from './file-head.ts'
import { settingsIn, type Settings } from './changes.ts'
import { damaged, oneByteText, plexIn, type Stream } from './stream.ts'

export interface TextPiece {
  readonly from: number
  readonly to: number
  readonly at: number
  readonly width: 1 | 2
  readonly settings: Settings
}
export interface OldText {
  readonly text: string
  readonly pieces: readonly TextPiece[]
  readonly hasQuickLooks: boolean
}
export function textIn(file: OldFile): OldText {
  const part = file.table('pieces'),
    changes: Stream[] = []
  let at = 0
  while (at < part.length && part.byte(at) === 1) {
    const size = part.word(at + 1)
    changes.push(part.part(at + 3, size))
    at += 3 + size
  }
  if (at >= part.length || part.byte(at) !== 2) damaged()
  const plex = plexIn(part.part(at + 5, part.long(at + 1)), 8),
    pieces: TextPiece[] = [],
    texts: string[] = []
  let end = 0,
    hasQuickLooks = false
  for (let i = 0; i < plex.count; i++) {
    const from = plex.at[i] ?? 0,
      to = plex.at[i + 1] ?? 0,
      about = plex.data(i),
      where = about.long(2),
      narrow = (where & 0x40000000) !== 0,
      start = narrow ? (where & 0x3fffffff) >>> 1 : where & 0x3fffffff,
      change = about.word(6)
    if (from !== end || to < from || to > file.main.length) damaged()
    if (to === from) continue
    end = to
    texts.push(narrow ? oneByteText(file.main.part(start, to - from).bytes) : file.main.text(start, to - from))
    if ((change & 1) === 0 && change !== 0) hasQuickLooks = true
    const more = (change & 1) === 1 ? changes[change >> 1] : undefined
    pieces.push({
      from,
      to,
      at: start,
      width: narrow ? 1 : 2,
      settings: more === undefined ? [] : [...settingsIn(more)],
    })
  }
  const told = Object.values(file.lengths).reduce((sum, letters) => sum + letters, 0)
  if (told > end) damaged()
  return { text: texts.join(''), pieces, hasQuickLooks }
}
