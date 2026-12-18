import type { Area } from '../model/cell.ts'
import { words } from './lasting.ts'
import { areaName, readAreaName, type NamedArea } from '../model/place.ts'
import type { SheetReader } from '../model/workbook.ts'
import type { Follow } from './follow.ts'
import type { Recording } from './recording.ts'

export function anchorAfter(anchor: string, follow: Follow, sheet: SheetReader): string | undefined {
  const named = readAreaName(anchor)
  if (named?.sheet !== follow.sheet || named.whole === 'sheet') return anchor
  const area = areaOfName(named, sheet)
  if (area === undefined || !follow.concerns(area)) return anchor
  const landed = follow.lands(area, named.whole === 'rows' ? 'rows' : named.whole === 'columns' ? 'columns' : area.fromRow === area.toRow && area.fromColumn === area.toColumn ? 'cell' : 'range')
  return landed === 'same' ? anchor : landed === 'gone' ? undefined : areaName(landed.sheet, landed.area, named.whole)
}
function areaOfName({ rows, columns }: NamedArea, sheet: SheetReader): Area | undefined {
  const fromRow = rows?.from ?? sheet.rows.keyAt(1), toRow = rows?.to ?? sheet.rows.keyAt(sheet.rows.length), fromColumn = columns?.from ?? sheet.columns.keyAt(1), toColumn = columns?.to ?? sheet.columns.keyAt(sheet.columns.length)
  return fromRow === undefined || toRow === undefined || fromColumn === undefined || toColumn === undefined ? undefined : { fromRow, toRow, fromColumn, toColumn }
}
export function followMargin(to: Recording, follow: Follow): void {
  const { comments, links, sources } = to.book.margin, sheet = to.sheet(follow.sheet)
  const moves = <T extends { readonly id: Id; readonly at: string }, Id>(list: readonly T[], at: (item: T, anchor: string) => T): readonly (readonly [Id, T | undefined])[] =>
    list.flatMap((item) => { const next = anchorAfter(item.at, follow, sheet); return next === item.at ? [] : [[item.id, next === undefined ? undefined : at(item, next)] as const] })
  to.comments(moves(comments, (c, at) => ({ ...c, at: words(at) })))
  to.citedLinks(moves(links, (l, at) => ({ ...l, at: words(at) })))
  to.sources(moves(sources, (s, at) => ({ ...s, at: words(at) })))
}
