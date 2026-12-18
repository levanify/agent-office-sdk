import { shownValue, type Cell, type Formula, type FormulaPart, type Reference } from '../model/cell.ts'
import { sameScalar } from './cell-values.ts'
import type { View } from './places.ts'

type Extent = Reference['area']
const sameKeys = (a: Extent, b: Extent): boolean => a.fromRow === b.fromRow && a.toRow === b.toRow && a.fromColumn === b.fromColumn && a.toColumn === b.toColumn
const unmoved = ({ rows, columns }: View['sheet'], area: Extent, shape: Reference['shape']): boolean =>
  (rows.untouched || shape === 'columns' || (rows.positionOf(area.fromRow) === area.fromRow && rows.positionOf(area.toRow) === area.toRow)) &&
  (columns.untouched || shape === 'rows' || (columns.positionOf(area.fromColumn) === area.fromColumn && columns.positionOf(area.toColumn) === area.toColumn))
function sameReference(a: Reference, b: Reference, now: View, before: View): boolean {
  if (a.sheet !== b.sheet || a.lastSheet !== b.lastSheet || a.shape !== b.shape || !sameKeys(a.area, b.area)) return false
  if (a.fixed.fromRow !== b.fixed.fromRow || a.fixed.toRow !== b.fixed.toRow || a.fixed.fromColumn !== b.fixed.fromColumn || a.fixed.toColumn !== b.fixed.toColumn) return false
  const on = a.sheet === undefined ? now.sheet : now.book.sheet(a.sheet)
  if (on === undefined || (a.sheet !== undefined && on.name !== before.book.sheet(a.sheet)?.name)) return false
  return (a.lastSheet === undefined || now.book.sheet(a.lastSheet)?.name === before.book.sheet(a.lastSheet)?.name) && unmoved(on, a.area, a.shape)
}
const sameParts = (a: readonly FormulaPart[], b: readonly FormulaPart[], now: View, before: View): boolean => a === b || (a.length === b.length && a.every((x, i) => { const y = b[i]; return typeof x === 'string' || typeof y === 'string' || y === undefined ? x === y : sameReference(x, y, now, before) }))
const sameArea = (a: Formula['area'], b: Formula['area'], now: View): boolean => (a === undefined || b === undefined ? a === b : sameKeys(a, b) && unmoved(now.sheet, a, 'range'))
export const sameFormula = (a: Formula | undefined, b: Formula | undefined, now: View, before: View): boolean =>
  a === undefined || b === undefined ? a === b : a.kind === b.kind && sameArea(a.area, b.area, now) && sameParts(a.parts, b.parts, now, before)
export const sameCell = (a: Cell, b: Cell, now: View, before: View): boolean =>
  a.style === b.style && sameScalar(a.typed, b.typed) && sameScalar(shownValue(a), shownValue(b)) && (a.result?.state === 'missing') === (b.result?.state === 'missing') && (a.rich === b.rich || JSON.stringify(a.rich) === JSON.stringify(b.rich)) && sameFormula(a.formula, b.formula, now, before)
