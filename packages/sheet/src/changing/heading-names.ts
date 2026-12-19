import { span } from '../model/boxes.ts'
import { shownValue, type Cell, type Scalar } from '../model/cell.ts'
import type { ColumnKey } from '../model/ids.ts'
import type { Table } from '../model/sheet-parts.ts'
import { freeHeading, uniqueName } from '../model/table-area.ts'
import { generalText } from '../values/reading.ts'

const asText = (value: Scalar): string => (value === null ? '' : typeof value === 'number' ? generalText(value) : typeof value === 'boolean' ? (value ? 'TRUE' : 'FALSE') : typeof value === 'object' ? value.error : value)
export const headingText = (cell: Cell | undefined): string => asText(shownValue(cell)).trim()
export const wantedHeading = ({ typed, formula }: { readonly typed?: Scalar | undefined; readonly formula?: unknown }): string => (formula === undefined ? asText(typed ?? null).trim() : '')
export interface Given { readonly name: string; readonly tried: readonly string[] }
export function nameGiven(wanted: string, taken: readonly string[]): Given {
  if (wanted !== '') { const name = uniqueName(wanted, taken); return { name, tried: name === wanted ? [name] : [wanted, ...span(2, Number(name.slice(wanted.length))).map((n) => `${wanted}${n}`)] } }
  const name = freeHeading(taken)
  return { name, tried: span(1, Number(name.slice('Column'.length))).map((n) => `Column${n}`) }
}
export function namesAdded(table: Table, wanted: readonly string[]): readonly Given[] {
  const taken: string[] = table.columns.map((c) => c.name)
  return wanted.map((one) => { const given = nameGiven(one, taken); taken.push(given.name); return given })
}
export function namesWritten(table: Table, wanted: ReadonlyMap<ColumnKey, string>): ReadonlyMap<ColumnKey, Given> {
  const taken: string[] = table.columns.filter((c) => !wanted.has(c.column)).map((c) => c.name), given = new Map<ColumnKey, Given>()
  for (const { column } of table.columns) { const one = wanted.get(column); if (one !== undefined) { const next = nameGiven(one, taken); taken.push(next.name); given.set(column, next) } }
  return given
}
