import { elementsOf, type Element } from '@office/ooxml'
import type { HtmlCell } from '@office/draw/editor'
import type { DocReader } from '../model/doc.ts'
import { paragraphsIn } from '../model/flow.ts'
import { allSeats } from '../model/table-grid.ts'

export type CopiedGrid = readonly (readonly (HtmlCell | undefined)[])[]
const mostColumns = 63
const chip = { width: 46, height: 34, gap: 6 } as const
export const links = (cell: HtmlCell | undefined): boolean => cell?.kept?.value !== undefined && cell.text !== ''
export const isBold = (cell: HtmlCell | undefined): boolean => {
  const weight = cell?.style.get('font-weight') ?? ''
  return weight === 'bold' || Number(weight) >= 600
}
export const hasHeading = ([first = [], ...more]: CopiedGrid): boolean =>
  more.length > 0 && (first[0]?.text === '' || first.every((cell) => typeof cell?.kept?.value !== 'number'))
export const widest = (grid: CopiedGrid): number => Math.max(...grid.map((row) => row.length))
export function besideMark(
  desk: { readonly width: number; readonly height: number },
  mark: { readonly x: number; readonly y: number; readonly height: number },
): { readonly x: number; readonly y: number } | undefined {
  if (mark.y < 0 || mark.y > desk.height) return undefined
  const low = mark.y + mark.height + chip.gap
  return {
    x: Math.max(chip.gap, Math.min(desk.width - chip.width - chip.gap, mark.x + chip.gap)),
    y: low + chip.height + chip.gap > desk.height ? mark.y - chip.height - chip.gap : low,
  }
}
export const fitsATable = (grid: CopiedGrid): boolean =>
  grid.length > 0 && grid.every((row) => row.length <= mostColumns)
export const permission = (allowed: string | undefined) =>
  allowed === 'oldIsFine'
    ? { title: 'Link results that may be old?', yes: 'Link them', no: 'Cancel' }
    : { title: 'Paste over linked numbers?', yes: 'Paste over them', no: 'Cancel' }
export function wordsIn(
  doc: DocReader,
  table: Element,
  grid: CopiedGrid,
  corner: { readonly fromRow: number; readonly fromColumn: number },
): readonly (readonly (string | undefined)[])[] {
  const seats = allSeats(table)
  return grid.map((row, r) =>
    row.map((_, c) => {
      const cell = seats[corner.fromRow + r]?.find((s) => s.column === corner.fromColumn + c)?.cell
      return cell === undefined
        ? undefined
        : [...paragraphsIn(elementsOf(cell))].map((p) => doc.inline(p).text).join('\v')
    }),
  )
}
