import { columnLetters } from '../model/address.ts'
import { boxIn } from '../model/boxes.ts'
import type { Filter } from '../model/sheet-parts.ts'
import type { SheetReader } from '../model/workbook.ts'
import type { FilterAsk } from './raw-edits.ts'
import { shownText } from './read-aloud.ts'
import type { FilterButton } from './sheet-marks.ts'
import type { SheetView } from './sheet-view.ts'

export const mostValues = 2_000
export function valuesUnder(view: SheetView, { spot, filter }: FilterButton): readonly string[] {
  const box = boxIn(view.sheet, filter.area), found = new Set<string>()
  if (box === undefined) return []
  for (let row = box.fromRow + 1; row <= Math.min(box.toRow, view.ground.used.rows) && found.size < mostValues; row++) found.add(shownText(view, row, spot.column).trim())
  return [...found].sort((a, b) => a === '' ? 1 : b === '' ? -1 : a.localeCompare(b, undefined, { numeric: true }))
}
export function asksOf(sheet: SheetReader, filter: Filter): readonly FilterAsk[] {
  return filter.columns.flatMap((c) => {
    const at = sheet.columns.positionOf(c.column), column = at === undefined ? undefined : columnLetters(at)
    if (column === undefined) return []
    return [{ column, ...(c.fill !== undefined ? { fill: c.fill } : c.font !== undefined ? { font: c.font } : c.top !== undefined ? { top: c.top } : c.conditions !== undefined ? { conditions: c.conditions.map(({ compare, value }) => ({ is: compare, value })), ...(c.both === true ? { both: true } : {}) } : { values: c.values ?? [], ...(c.blanks === true ? { blanks: true } : {}) }) }]
  })
}
export const compares = [{ value: 'equal', says: 'Is' }, { value: 'notEqual', says: 'Is not' }, { value: 'contains', says: 'Contains' }, { value: 'begins', says: 'Begins with' }, { value: 'ends', says: 'Ends with' }, { value: 'greaterThan', says: 'Is more than' }, { value: 'greaterThanOrEqual', says: 'Is at least' }, { value: 'lessThan', says: 'Is less than' }, { value: 'lessThanOrEqual', says: 'Is at most' }] as const
export type Compare = (typeof compares)[number]['value']
const escaped = (text: string): string => text.replace(/[*?~]/g, '~$&')
export const conditionOf = (is: Compare, value: string): { readonly is: string; readonly value: string } => (is === 'contains' ? { is: 'equal', value: `*${escaped(value)}*` } : is === 'begins' ? { is: 'equal', value: `${escaped(value)}*` } : is === 'ends' ? { is: 'equal', value: `*${escaped(value)}` } : { is, value })
export function readCondition(c: { readonly is: string; readonly value: string } | undefined): { readonly is: Compare; readonly value: string } {
  if (c === undefined) return { is: 'equal', value: '' }
  const starts = c.value.startsWith('*'), ends = /(?:^|[^~])(?:~~)*\*$/.test(c.value), bare = c.value.replace(/^\*/, starts && c.is === 'equal' ? '' : '*').slice(0, ends && c.is === 'equal' ? -1 : undefined).replace(/~([*?~])/g, '$1')
  if (c.is === 'equal' && (starts || ends)) return { is: starts && ends ? 'contains' : starts ? 'ends' : 'begins', value: bare }
  return { is: compares.find((x) => x.value === c.is)?.value ?? 'equal', value: c.value }
}
