import { span } from '../model/boxes.ts'
import type { Scalar } from '../model/cell.ts'
import type { ColumnKey } from '../model/ids.ts'
import type { Table } from '../model/sheet-parts.ts'
import { freeHeading, uniqueName } from '../model/table-area.ts'
import { asText } from '../calculator/heading-text.ts'
export { headingText } from '../calculator/heading-text.ts'

export const wantedHeading = ({
  typed,
  formula,
}: {
  readonly typed?: Scalar | undefined
  readonly formula?: unknown
}): string => (formula === undefined ? asText(typed ?? null) : '')
export interface Given {
  readonly name: string
  readonly tried: readonly string[]
}
export function nameGiven(wanted: string, taken: readonly string[]): Given {
  if (wanted !== '') {
    const name = uniqueName(wanted, taken)
    return {
      name,
      tried:
        name === wanted ? [name] : [wanted, ...span(2, Number(name.slice(wanted.length))).map((n) => `${wanted}${n}`)],
    }
  }
  const name = freeHeading(taken)
  return { name, tried: span(1, Number(name.slice('Column'.length))).map((n) => `Column${n}`) }
}
export function namesAdded(table: Table, wanted: readonly string[]): readonly Given[] {
  const taken: string[] = table.columns.map((c) => c.name)
  return wanted.map((one) => {
    const given = nameGiven(one, taken)
    taken.push(given.name)
    return given
  })
}
export function namesWritten(table: Table, wanted: ReadonlyMap<ColumnKey, string>): ReadonlyMap<ColumnKey, Given> {
  const taken: string[] = table.columns.filter((c) => !wanted.has(c.column)).map((c) => c.name),
    given = new Map<ColumnKey, Given>()
  for (const { column } of table.columns) {
    const one = wanted.get(column)
    if (one !== undefined) {
      const next = nameGiven(one, taken)
      taken.push(next.name)
      given.set(column, next)
    }
  }
  return given
}
