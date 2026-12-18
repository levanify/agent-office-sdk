import { elementsOf, withChildren, type Element } from '@office/ooxml'
import type { DocReader } from './doc.ts'
import { rowsOf } from './flow.ts'
import type { Step } from './steps.ts'
import { mapRows } from './table-changes.ts'
import { insteadOf, putting, type FoundBlock } from './targets.ts'
import { idOf } from './tree.ts'

export const withRowsAt = (table: Element, before: number, rows: readonly Element[]): Element => {
  const count = rowsOf(table).length
  return mapRows(table, (row, at) => (at === before ? [...rows, row] : before >= count && at === count - 1 ? [row, ...rows] : [row]))
}
export const onlyRows = (table: Element, rows: readonly Element[]): Element => withChildren(table, [...elementsOf(table).filter((c) => c.name === 'w:tblPr' || c.name === 'w:tblGrid'), ...rows])
export function rowsPut(doc: DocReader, { id, element }: FoundBlock, before: number, rows: readonly Element[]): readonly Step[] {
  const all = rowsOf(element), above = all[before - 1], aboveId = above === undefined ? null : idOf(above) ?? null, direct = elementsOf(element)
  if (above !== undefined && !direct.includes(above)) return insteadOf(doc, [withRowsAt(element, before, rows)])
  return [putting({ inside: id, after: aboveId }, rows)]
}
export function rowsTaken(doc: DocReader, { element }: FoundBlock, after: Element): readonly Step[] {
  const direct = new Set(elementsOf(element)), before = rowsOf(element), left = new Map(rowsOf(after).map((r) => [idOf(r), r]))
  if (before.some((r) => !direct.has(r))) return insteadOf(doc, [after])
  const gone = before.filter((r) => !left.has(idOf(r))), changed = before.flatMap((r) => { const now = left.get(idOf(r)); return now === undefined || now === r ? [] : [now] })
  return [...insteadOf(doc, changed), { kind: 'take', ids: gone.flatMap((r) => idOf(r) ?? []) }]
}
