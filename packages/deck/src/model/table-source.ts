import { z } from 'zod'
import { refuse } from '@office/core'
import { cellsIn, LinkedNumber } from '@office/draw'
import { columnLetters } from './address.ts'
import type { DeckChange } from './changes.ts'
import type { Texts } from './table-edit.ts'

export const TableSource = z
  .strictObject({
    artifact: LinkedNumber.shape.artifact,
    range: z
      .string()
      .min(1)
      .max(2000)
      .describe('Sheet-qualified rectangle with one source cell per table cell, such as Sales!B3:C8'),
    sourceRevision: z.int().nonnegative().optional().describe('Require the model revision seen in preview'),
  })
  .describe('Keep these cells linked to the spreadsheet. Use instead of content. Up to 500 cells.')

type Source = z.infer<typeof TableSource>
interface Input {
  readonly source?: Source | undefined
  readonly content?: z.infer<typeof Texts> | undefined
}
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

export function tableContent({ source, content }: Input, rows?: number, columns?: number) {
  if (source === undefined) return content
  if (content !== undefined) return refuse('invalid', 'Choose either linked spreadsheet cells or content')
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
      linked: { artifact, address: sheet + columnLetters(box.column + x) + (box.row + y) },
    })),
  )
}

export function sourceCheck(source: Source | undefined, linked: readonly DeckChange[]) {
  if (source === undefined) return undefined
  let revision = source.sourceRevision
  for (const change of linked) {
    if (change.kind !== 'link' || change.link === undefined) continue
    revision ??= change.link.revision
    if (change.link.revision !== revision)
      return refuse('invalid', 'The spreadsheet revision changed. Preview the range again')
  }
  return undefined
}
