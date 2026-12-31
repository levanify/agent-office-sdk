import { taking, readAs, frozen, refuse, type Refusal } from '@office/core'
import { Result, Schema } from 'effect'
import { fieldsOf } from './fields.ts'
import type { Cell, Selection } from './selection.ts'

export type ChartView = Pick<Selection, 'rows' | 'fields' | 'hiddenRows' | 'hiddenColumns'>
const rectangle = taking({
  top: Schema.Natural,
  left: Schema.Natural,
  height: Schema.Int.check(Schema.isGreaterThanOrEqualTo(2)),
  width: Schema.Int.check(Schema.isGreaterThanOrEqualTo(2)),
  transpose: Schema.Boolean,
})
export type PreviewWindow = typeof rectangle.Type

export function previewWindow(source: Selection, region: unknown): ChartView | Refusal {
  const parsed = readAs(rectangle, region)
  const invalid = refuse('invalid', 'Choose at least two rows and two columns inside the selection.')
  if (Result.isFailure(parsed)) return invalid
  const { top, left, height, width, transpose } = parsed.success
  if (top + height > source.rows.length || left + width > source.fields.length) return invalid
  const rows: Cell[][] = Array.from({ length: transpose ? width : height }, () => [])
  for (const [r, row] of source.rows.slice(top, top + height).entries()) {
    for (const [c, cell] of row.slice(left, left + width).entries()) rows[transpose ? c : r]?.push(cell)
  }
  const vertical = source.hiddenRows.slice(top, top + height),
    horizontal = source.hiddenColumns.slice(left, left + width)
  return frozen({
    rows,
    fields: fieldsOf(rows),
    hiddenRows: transpose ? horizontal : vertical,
    hiddenColumns: transpose ? vertical : horizontal,
  })
}
