import { SourceId, type Source } from '@office/draw'
import { areaIn, boxIn, cellsIn, crosses, joined, minus } from '../model/boxes.ts'
import type { Box } from '../model/address.ts'
import type { SheetId } from '../model/ids.ts'
import { areaName, readAreaName } from '../model/place.ts'
import type { SheetReader } from '../model/workbook.ts'
import { words } from './lasting.ts'
import type { Recording } from './recording.ts'

function boxAt(sheet: SheetReader, at: string): Box | undefined {
  const named = readAreaName(at)
  return named?.sheet !== sheet.id || named.rows === undefined || named.columns === undefined ? undefined : boxIn(sheet, { fromRow: named.rows.from, toRow: named.rows.to, fromColumn: named.columns.from, toColumn: named.columns.to })
}
export function splitSources(to: Recording, id: SheetId, pieces: (box: Box) => readonly Box[]): void {
  const sheet = to.sheet(id), changes: (readonly [SourceId, Source | undefined])[] = []
  for (const source of to.book.margin.sources) {
    const box = boxAt(sheet, source.at), parts = box === undefined ? [] : pieces(box), [first] = parts
    if (box === undefined || parts.length === 1 && first !== undefined && cellsIn(first) === cellsIn(box)) continue
    if (first === undefined) changes.push([source.id, undefined])
    for (const [i, part] of parts.entries()) {
      const area = areaIn(sheet, part), own = i === 0 || area === undefined ? source.id : SourceId.parse(`${source.id}x${area.fromRow}x${area.fromColumn}`)
      if (area !== undefined) changes.push([own, { ...source, id: own, at: words(areaName(id, area, 'cells')) }])
    }
  }
  if (changes.length > 0) to.sources(changes)
}
export function linksGo(to: Recording, id: SheetId, boxes: readonly Box[]): void {
  const { links, sources } = to.book.margin, sheet = to.sheet(id)
  if (links.length === 0 && sources.length === 0) return
  to.citedLinks(links.filter((l) => { const box = boxAt(sheet, l.at); return box !== undefined && boxes.some((b) => crosses(b, box)) }).map((l) => [l.id, undefined]))
  splitSources(to, id, (box) => { const hit = boxes.filter((b) => crosses(b, box)); return hit.length === 0 ? [box] : joined(hit.reduce<readonly Box[]>((left, b) => left.flatMap((piece) => minus(piece, b)), [box])) })
}
