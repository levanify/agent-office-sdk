import type { RawEdit } from '@office/core'
import type { TextStyleInput } from '../model/style-input.ts'
import type { DocView } from './doc-view.ts'
import { setTableCells, setTextStyle } from './raw-edits.ts'
import { reached } from './stretch-edits.ts'

export function styleEdits(view: DocView, style: TextStyleInput | undefined, named?: string): readonly RawEdit[] {
  const { over, doc } = view, flow = view.flowOf(over.from.block), { table } = view.look
  if (flow === undefined) return []
  if (table?.many === true && style !== undefined) return [setTableCells(table.table, table.address, { style: { style } })]
  return reached(doc, flow, over).flatMap((r) => (r.to === r.from && !r.whole ? [] : [setTextStyle(r.block, style ?? {}, r.whole ? undefined : { from: r.from, to: r.to }, named)]))
}
