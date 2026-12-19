import { readTyped, textForTyping, type Reading } from '@office/sheet'
import type { Cell, Look, Part, Typed } from '../states/viewing.ts'

const daysFirst = (): boolean => { const parts = new Intl.DateTimeFormat().formatToParts(new Date(2026, 10, 22)); return parts.findIndex((p) => p.type === 'day') < parts.findIndex((p) => p.type === 'month') }
const readingOf = (cell: Cell | undefined, date1904: boolean): Reading => ({ format: cell?.format ?? 'General', date1904, dayFirst: daysFirst(), year: new Date().getFullYear() })
const asLines = (text: string): string => text.replaceAll('\v', '\n')
const cellAt = ({ grid }: Part, at: string): Cell | undefined => grid?.cells.find((c) => c.at === at)

export interface Standing { readonly text: string; readonly shown: string; readonly place: string; readonly kind: string; readonly why?: string | undefined; readonly linked?: boolean | undefined }
export function standing(part: Part, spot: string): Standing | undefined {
  if (part.grid !== undefined) {
    const cell = cellAt(part, spot), text = cell === undefined ? '' : cell.formula ?? textForTyping(cell.value ?? null, cell.quoted === true, readingOf(cell, part.grid.date1904))
    return { text, shown: cell?.shown ?? '', place: placeOfCell(part, spot), kind: 'cell', why: cell?.why }
  }
  const its = part.spots.find((s) => s.id === spot)
  return its === undefined ? undefined : { text: asLines(its.text), shown: asLines(its.text), place: its.place, kind: its.kind, why: its.why, linked: its.linked }
}
export const placeOfCell = ({ place }: Part, at: string): string => place.slice(0, place.lastIndexOf('!') + 1) + at

export interface Stretch { readonly from: number; readonly to: number; readonly text: string }
const isHalf = (text: string, at: number): boolean => at > 0 && at < text.length && /[\uDC00-\uDFFF]/.test(text.charAt(at))
export function stretchOf(before: string, after: string): Stretch {
  const most = Math.min(before.length, after.length)
  let from = 0, end = 0
  while (from < most && before[from] === after[from]) from++
  while (from > 0 && (isHalf(before, from) || isHalf(after, from))) from--
  while (end < most - from && before[before.length - 1 - end] === after[after.length - 1 - end]) end++
  while (end > 0 && (isHalf(before, before.length - end) || isHalf(after, after.length - end))) end--
  return { from, to: before.length - end, text: after.slice(from, after.length - end) }
}
export function editsFor({ spot, text, before, look }: Pick<Typed, 'spot' | 'text' | 'before' | 'look'>, linksMayGo: boolean): readonly object[] {
  const { part, type } = look
  if (part.grid === undefined) {
    const { from, to, text: written } = stretchOf(before, text)
    return [{ edit: 'setText', at: spot, text: type === 'document' ? written.replaceAll('\n', '\v') : written, part: { from, to }, ...(linksMayGo ? { linksMayGo } : {}) }]
  }
  const { value, format } = readTyped(text, readingOf(cellAt(part, spot), part.grid.date1904)), at = placeOfCell(part, spot)
  return [{ edit: 'setCells', at, values: [[value]] }, ...(format === undefined ? [] : [{ edit: 'setStyle', range: at, numberFormat: format }])]
}
