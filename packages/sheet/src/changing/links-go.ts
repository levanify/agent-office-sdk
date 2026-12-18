import { boxIn, crosses } from '../model/boxes.ts'
import type { Box } from '../model/address.ts'
import type { SheetId } from '../model/ids.ts'
import { readAreaName } from '../model/place.ts'
import type { Recording } from './recording.ts'

export function linksGo(to: Recording, id: SheetId, boxes: readonly Box[]): void {
  const { links, sources } = to.book.margin, sheet = to.sheet(id)
  if (links.length === 0 && sources.length === 0) return
  const hit = (at: string): boolean => {
    const named = readAreaName(at), box = named?.sheet !== id || named.rows === undefined || named.columns === undefined ? undefined : boxIn(sheet, { fromRow: named.rows.from, toRow: named.rows.to, fromColumn: named.columns.from, toColumn: named.columns.to })
    return box !== undefined && boxes.some((b) => crosses(b, box))
  }
  to.citedLinks(links.filter((l) => hit(l.at)).map((l) => [l.id, undefined]))
  to.sources(sources.filter((s) => hit(s.at)).map((s) => [s.id, undefined]))
}
