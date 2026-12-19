import { z } from 'zod'
import { isOurCopy } from './known-copy.ts'

const CopiedCells = z.object({ file: z.string().min(1), sheet: z.string().min(1), rows: z.array(z.int().min(1)).min(1), columns: z.array(z.string().regex(/^[A-Z]{1,3}$/)).min(1) })
export type CopiedCells = z.infer<typeof CopiedCells>
export const copiedCellsMark = 'data-ao-cells'
export function copiedCellsIn(html: string): CopiedCells | undefined {
  const table = new DOMParser().parseFromString(html, 'text/html').querySelector(`table[${copiedCellsMark}]`), refuse = (): undefined => undefined
  if (table === null || !isOurCopy(table.getAttribute('data-ao-clip') ?? '')) return undefined
  try { return CopiedCells.safeParse(JSON.parse(table.getAttribute(copiedCellsMark) ?? '')).data } catch { return refuse() }
}
export function addressOfCopied({ sheet, rows, columns }: CopiedCells, row: number, column: number): string | undefined {
  const line = rows[row], letters = columns[column]
  return line === undefined || letters === undefined ? undefined : `${sheet}!${letters}${line}`
}
export function spanOfCopied({ sheet, rows, columns }: CopiedCells): string {
  const first = `${columns[0] ?? ''}${rows[0] ?? ''}`, last = `${columns.at(-1) ?? ''}${rows.at(-1) ?? ''}`
  return first === last ? `${sheet}!${first}` : `${sheet}!${first}:${last}`
}
