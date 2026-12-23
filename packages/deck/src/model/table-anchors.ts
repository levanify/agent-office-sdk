import { UserText } from '@office/core'
import { child, type Element } from '@office/ooxml'
import { anchorOf, placeAt, type CellPlace } from './address.ts'
import { cellPlace } from './cells.ts'
import type { DeckChange } from './changes.ts'
import { holderOf } from './comment-anchor.ts'
import type { DeckReader } from './deck.ts'
import { marksIn } from './link-fields.ts'
import { cellsOf, rowsOf } from './table-cells.ts'
import { columnIds, rowIds } from './table-ids.ts'
import { ownersOf } from './table-shape.ts'
import type { FoundShape } from './targets.ts'

function cellAt(table: Element, row: number, column: number): CellPlace | undefined {
  const r = rowIds(table)[row],
    c = columnIds(table)[column]
  return r === undefined || c === undefined ? undefined : { row: r, column: c }
}
export function ownerOf(table: Element, cell: CellPlace): CellPlace | undefined {
  const at = cellPlace(table, cell)?.at,
    owner = at === undefined ? undefined : ownersOf(table)[at.row]?.[at.column]
  return owner === undefined ? undefined : cellAt(table, owner.row, owner.column)
}
function movedTo(before: Element, after: Element, cell: CellPlace): CellPlace | undefined {
  const stays = ownerOf(after, cell)
  if (stays !== undefined) return stays
  const owners = ownersOf(before),
    at = cellPlace(before, cell)?.at,
    mine = at === undefined ? undefined : owners[at.row]?.[at.column]
  for (const [row, line] of owners.entries())
    for (const [column, owner] of line.entries()) {
      const same = owner.row === mine?.row && owner.column === mine.column ? cellAt(before, row, column) : undefined,
        next = same === undefined ? undefined : ownerOf(after, same)
      if (next !== undefined) return next
    }
  return undefined
}
export function movedAnchors(
  deck: DeckReader,
  place: Pick<FoundShape, 'slide' | 'shape'>,
  before: Element,
  after: Element,
): readonly DeckChange[] {
  const whole = anchorOf(place),
    homes = new Map<string, CellPlace>()
  rowsOf(after).forEach((r, row) => {
    cellsOf(r).forEach((c, column) => {
      const home = cellAt(after, row, column)
      if (home !== undefined) for (const mark of marksIn(child(c, 'a:txBody'))) homes.set(mark, home)
    })
  })
  const nextHome = (at: UserText): UserText | undefined => {
    const holder = holderOf(at),
      home = next(UserText.parse(holder))
    return home === undefined ? undefined : UserText.parse(`${home}${at.slice(holder.length)}`)
  }
  const next = (at: UserText): UserText | undefined => {
    const { cell, mark } = at.startsWith(`${whole}/`) ? (placeAt(deck, at) ?? {}) : {},
      home = cell === undefined ? undefined : mark === undefined ? movedTo(before, after, cell) : homes.get(mark)
    const moved = home === undefined ? at : anchorOf({ ...place, cell: home, ...(mark === undefined ? {} : { mark }) })
    return moved === at ? undefined : moved
  }
  const { comments, links, sources } = deck.margin
  return [
    ...comments.flatMap((comment): readonly DeckChange[] => {
      const at = nextHome(comment.at)
      return at === undefined ? [] : [{ kind: 'commentPlace', id: comment.id, at }]
    }),
    ...links.flatMap((link): readonly DeckChange[] => {
      const at = next(link.at)
      return at === undefined ? [] : [{ kind: 'link', id: link.id, link: { ...link, at } }]
    }),
    ...sources.flatMap((source): readonly DeckChange[] => {
      const at = next(source.at)
      return at === undefined ? [] : [{ kind: 'source', id: source.id, source: { ...source, at } }]
    }),
  ]
}
