import { Result, Schema } from 'effect'
import { readAs } from '@office/core'
import { isOurCopy } from './known-copy.ts'

const CopiedCells = Schema.Struct({
  file: Schema.String.check(Schema.isMinLength(1)),
  sheet: Schema.String.check(Schema.isMinLength(1)),
  rows: Schema.Array(Schema.Int.check(Schema.isGreaterThanOrEqualTo(1))).check(Schema.isMinLength(1)),
  columns: Schema.Array(Schema.String.check(Schema.isPattern(/^[A-Z]{1,3}$/))).check(Schema.isMinLength(1)),
})
export type CopiedCells = typeof CopiedCells.Type
export const copiedCellsMark = 'data-ao-cells'
export function copiedCellsIn(html: string): CopiedCells | undefined {
  const table = new DOMParser().parseFromString(html, 'text/html').querySelector(`table[${copiedCellsMark}]`),
    refuse = (): undefined => undefined
  if (table === null || !isOurCopy(table.getAttribute('data-ao-clip') ?? '')) return undefined
  try {
    return Result.getOrUndefined(readAs(CopiedCells, JSON.parse(table.getAttribute(copiedCellsMark) ?? '')))
  } catch {
    return refuse()
  }
}
export function addressOfCopied(
  { sheet, rows, columns }: CopiedCells,
  row: number,
  column: number,
): string | undefined {
  const line = rows[row],
    letters = columns[column]
  return line === undefined || letters === undefined ? undefined : `${sheet}!${letters}${line}`
}
export function spanOfCopied({ sheet, rows, columns }: CopiedCells): string {
  const first = `${columns[0] ?? ''}${rows[0] ?? ''}`,
    last = `${columns.at(-1) ?? ''}${rows.at(-1) ?? ''}`
  return first === last ? `${sheet}!${first}` : `${sheet}!${first}:${last}`
}
