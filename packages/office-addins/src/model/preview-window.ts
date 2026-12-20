import { frozen, refuse, type Refusal } from '@office/core'
import { z } from 'zod'
import { fieldsOf } from './fields.ts'
import type { Cell, Selection } from './selection.ts'

export type ChartView = Pick<Selection, 'rows' | 'fields' | 'hiddenRows' | 'hiddenColumns'>
const rectangle = z.strictObject({
  top: z.int().nonnegative(), left: z.int().nonnegative(), height: z.int().min(2), width: z.int().min(2), transpose: z.boolean(),
})
export type PreviewWindow = z.infer<typeof rectangle>

export function previewWindow(source: Selection, region: unknown): ChartView | Refusal {
  const parsed = rectangle.safeParse(region)
  const invalid = refuse('invalid', 'Choose at least two rows and two columns inside the selection.')
  if (!parsed.success) return invalid
  const { top, left, height, width, transpose } = parsed.data
  if (top + height > source.rows.length || left + width > source.fields.length) return invalid
  const rows: Cell[][] = Array.from({ length: transpose ? width : height }, () => [])
  for (const [r, row] of source.rows.slice(top, top + height).entries()) {
    for (const [c, cell] of row.slice(left, left + width).entries()) rows[transpose ? c : r]?.push(cell)
  }
  const vertical = source.hiddenRows.slice(top, top + height), horizontal = source.hiddenColumns.slice(left, left + width)
  return frozen({ rows, fields: fieldsOf(rows), hiddenRows: transpose ? horizontal : vertical, hiddenColumns: transpose ? vertical : horizontal })
}
