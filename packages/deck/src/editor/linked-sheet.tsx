import type { ComponentType, ReactNode } from 'react'
import { cellsIn } from '@office/draw'
import { usePart, type SheetFrameInput, useRead } from '@office/draw/editor'
import { columnLetters, findPlace } from '../model/address.ts'
import type { DeckReader } from '../model/deck.ts'
import { columnIds, rowIds, tableIn } from '../model/table-ids.ts'
import type { DeckView } from './deck-view.ts'
import { updateLinks } from './raw-edits.ts'

function mappedRange(deck: DeckReader, at: string) {
  const table = tableIn(findPlace(deck, at)?.shape?.shown)
  if (table === undefined) return undefined
  const rows = rowIds(table),
    columns = columnIds(table)
  const links = deck.margin.links.filter((l) => l.at.startsWith(at + '/'))
  if (links.length !== rows.length * columns.length || links.length === 0) return undefined
  const byCell = new Map(links.map((link) => [link.at.slice(0, link.at.lastIndexOf('/')), link]))
  const first = byCell.get(at + '/' + rows[0] + '/' + columns[0])
  const start = cellsIn(first?.address)
  if (first === undefined || start === undefined) return undefined
  for (const [y, row] of rows.entries()) {
    for (const [x, column] of columns.entries()) {
      const link = byCell.get(at + '/' + row + '/' + column),
        cell = cellsIn(link?.address)
      if (
        link?.artifact !== first.artifact ||
        cell?.sheet !== start.sheet ||
        cell.row !== start.row + y ||
        cell.column !== start.column + x ||
        cell.lastRow !== cell.row ||
        cell.lastColumn !== cell.column
      )
        return undefined
    }
  }
  const end = columnLetters(start.column + columns.length - 1) + (start.row + rows.length - 1)
  return { artifact: first.artifact, range: links.length === 1 ? first.address : first.address + ':' + end }
}

export function LinkedSheet({
  view,
  Sheet,
}: {
  readonly view: DeckView
  readonly Sheet: ComponentType<SheetFrameInput>
}): ReactNode {
  const { shapes, canEdit, writing, slide } = usePart(view.followers, 'state', () => view.look),
    [shape] = shapes,
    at = slide + '/' + (shape?.id ?? '')
  const source = useRead(view.host, ({ reader }) => mappedRange(reader, at))
  if (writing || shapes.length !== 1 || shape?.kind !== 'table') return null
  if (source === undefined) return null
  const { artifact, range } = source
  const refresh = (revision: number): boolean => {
    return view.edit([updateLinks([at], [{ artifact, revision }])], 'Update slide table')
  }
  return (
    <Sheet
      key={JSON.stringify([at, artifact, range])}
      parent={view.host.view().id}
      parentKind="deck"
      artifact={artifact}
      at={at}
      range={range}
      refresh={canEdit && view.can('updateLinks') ? refresh : undefined}
      returnFocus={view.takeKeys}
    />
  )
}
