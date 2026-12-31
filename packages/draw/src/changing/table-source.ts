import { Schema } from 'effect'
import { taking, refuse } from '@office/core'
import { cellsIn } from '../charts/table-place.ts'
import { letters } from '../charts/table-layout.ts'
import { LinkedNumber } from './linking.ts'

export const TableSource = taking({
  artifact: LinkedNumber.fields.artifact,
  range: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(2000)).annotate({
    description: 'Sheet-qualified rectangle with one source cell per table cell, such as Sales!B3:C8',
  }),
  sourceRevision: Schema.optional(
    Schema.Natural.annotate({ description: 'Require the model revision seen in preview' }),
  ),
}).annotate({ description: 'Keep these cells linked to the spreadsheet. Use instead of content. Up to 500 cells.' })

type Source = typeof TableSource.Type
export function sourceDimensions(range: string) {
  const box = cellsIn(range)
  if (
    box === undefined ||
    box.row < 1 ||
    box.lastColumn > 16384 ||
    box.lastRow > 1048576 ||
    box.lastRow < box.row ||
    box.lastColumn < box.column
  )
    return refuse('invalid', 'Name a spreadsheet range such as Sales!B3:C8')
  const height = box.lastRow - box.row + 1,
    width = box.lastColumn - box.column + 1
  if (height * width > 500) return refuse('invalid', 'Link up to 500 table cells at a time')
  return { box, height, width }
}

export function linkedTable(source: Source, rows?: number, columns?: number) {
  const { artifact, range } = source,
    size = sourceDimensions(range)
  if ('refused' in size) return size
  const { box, height, width } = size
  if ((rows !== undefined && rows !== height) || (columns !== undefined && columns !== width))
    return refuse(
      'invalid',
      `Choose a range with ${rows ?? height} rows and ${columns ?? width} columns to match the table cells`,
    )

  const sheet = range.slice(0, range.lastIndexOf('!') + 1).trim()
  return Array.from({ length: height }, (_, y) =>
    Array.from({ length: width }, (_, x) => ({
      linked: { artifact, address: sheet + letters(box.column + x) + (box.row + y) },
    })),
  )
}

export function sourceCheck(
  source: Source | undefined,
  linked: readonly { readonly kind: string; readonly link?: { readonly revision: number } | null | undefined }[],
) {
  if (source === undefined) return undefined
  let revision = source.sourceRevision
  for (const change of linked) {
    if (change.kind !== 'link' || change.link === undefined || change.link === null) continue
    revision ??= change.link.revision
    if (change.link.revision !== revision)
      return refuse('invalid', 'The spreadsheet revision changed. Preview the range again')
  }
  return undefined
}
