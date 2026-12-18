import type { Source, SourceId } from '@office/draw'
import type { Box } from '../model/address.ts'
import { crosses } from '../model/boxes.ts'
import type { SheetId } from '../model/ids.ts'
import { boxAt, cutInto, piecesWithout } from '../model/source-pieces.ts'
import type { Recording } from './recording.ts'

export function splitSources(to: Recording, id: SheetId, pieces: (box: Box) => readonly Box[]): void {
  const sheet = to.sheet(id), changes: (readonly [SourceId, Source | undefined])[] = []
  for (const source of to.book.margin.sources) {
    const left = cutInto(sheet, source, pieces)
    if (left.length === 1 && left[0] === source) continue
    if (left.length === 0) changes.push([source.id, undefined])
    for (const piece of left) changes.push([piece.id, piece])
  }
  if (changes.length > 0) to.sources(changes)
}
export function linksGo(to: Recording, id: SheetId, boxes: readonly Box[]): void {
  const { links, sources } = to.book.margin, sheet = to.sheet(id)
  if (links.length === 0 && sources.length === 0) return
  to.citedLinks(links.filter((l) => { const box = boxAt(sheet, l.at); return box !== undefined && boxes.some((b) => crosses(b, box)) }).map((l) => [l.id, undefined]))
  splitSources(to, id, piecesWithout(boxes))
}
