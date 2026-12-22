import { useState, type ComponentType, type ReactNode } from 'react'
import { cellsIn, type Link } from '@office/draw'
import { SheetPreview, usePart, useRead, type SheetFrameInput } from '@office/draw/editor'
import type { DocReader } from '../model/doc.ts'
import { elementsOf } from '@office/ooxml'
import { flowing } from '../model/flow.ts'
import { readBlockId } from '../model/ids.ts'
import { allSeats, columnLetters } from '../model/table-grid.ts'
import { linksIn } from '../model/targets.ts'
import { idOf } from '../model/tree.ts'
import type { DocView } from './doc-view.ts'
import type { Open } from './panel-fields.tsx'
import { addLiveTable, updateLinks } from './raw-edits.ts'
import { SpreadsheetFinder } from './spreadsheet-finder.tsx'

function liveRange(doc: DocReader, table: string) {
  const id = readBlockId(table),
    node = id === undefined ? undefined : doc.find(id)
  if (node?.name !== 'w:tbl') return undefined
  const rows = allSeats(node),
    width = rows[0]?.length ?? 0
  if (width === 0 || rows.length * width > 500) return undefined
  const byId = new Map<string, Link>(doc.margin.links.map((l) => [l.id, l]))
  const ids: string[] = []
  const first = byId.get(linksIn([node])[0] ?? ''),
    start = cellsIn(first?.address)
  if (first === undefined || start === undefined) return undefined
  let head: string | undefined
  for (const [y, row] of rows.entries()) {
    if (row.length !== width) return undefined
    for (const [x, seat] of row.entries()) {
      const [key, extra] = linksIn([seat.cell]),
        link = byId.get(key ?? ''),
        cell = cellsIn(link?.address)
      const [p, more] = flowing(elementsOf(seat.cell))
      if (
        seat.wide !== 1 ||
        seat.merge !== 'none' ||
        seat.column !== x ||
        extra !== undefined ||
        link?.artifact !== first.artifact ||
        cell?.sheet !== start.sheet ||
        cell.row !== start.row + y ||
        cell.column !== start.column + x ||
        cell.lastColumn !== cell.column ||
        cell.lastRow !== cell.row ||
        p?.name !== 'w:p' ||
        more !== undefined ||
        doc.inline(p).text !== link.shown
      )
        return undefined
      head ??= idOf(p)
      ids.push(link.id)
    }
  }
  const end = columnLetters(start.column + width - 2) + (start.row + rows.length - 1)
  return { artifact: first.artifact, range: ids.length === 1 ? first.address : first.address + ':' + end, ids, head }
}
function insert(view: DocView, artifact: string, range: string, revision: number) {
  const old = new Set(view.doc.blocks.map((b) => b.id))
  const { block, at } = view.over.to
  view.openDialog(undefined)
  if (!view.edit([addLiveTable({ after: block }, { artifact, range, sourceRevision: revision })], 'Insert live sheet'))
    return
  const select = () => {
    if (view.over.to.block !== block || view.over.to.at !== at) return
    const [table, other] = view.doc.blocks.filter((b) => b.kind === 'table' && !old.has(b.id))
    if (table === undefined || other !== undefined) return
    const made = liveRange(view.doc, table.id)
    if (made?.head !== undefined && made.artifact === artifact) view.goToPlace(made.head)
  }
  if (view.host.view().waiting === 0) return select()
  const stop = view.lifetime.follow(view.host.subscribe, () => {
    if (view.host.view().waiting > 0) return
    stop()
    select()
  })
}
export function LiveSheetChoice({ view }: Open): ReactNode {
  const [file, choose] = useState('')
  return (
    <div className="ao-stack">
      <SpreadsheetFinder view={view} file={file} onFile={choose} />
      <SheetPreview
        file={file}
        columns={63}
        ask={view.host.ask}
        onInsert={(range, sample) => {
          insert(view, file, range, sample.revision)
        }}
      />
    </div>
  )
}
export function LinkedTable({ view, Sheet }: Open & { readonly Sheet: ComponentType<SheetFrameInput> }): ReactNode {
  const table = usePart(view.followers, 'state', () => view.lookShown.table?.table)
  const canEdit = usePart(view.followers, 'state', () => view.canEdit && view.can('updateLinks'))
  const { id, source } = useRead(view.host, ({ reader, id }) => ({
    id,
    source: table === undefined ? undefined : liveRange(reader, table),
  }))
  if (table === undefined || source === undefined) return null
  const { artifact, range, ids } = source
  const refresh = (revision: number) => view.edit([updateLinks(ids, [{ artifact, revision }])], 'Update document table')
  return (
    <Sheet
      key={JSON.stringify([table, artifact, range, ids])}
      parent={id}
      parentKind="document"
      at={table}
      artifact={artifact}
      range={range}
      refresh={canEdit ? refresh : undefined}
      returnFocus={() => {
        view.lifetime.frame(view.takeKeys)
      }}
    />
  )
}
