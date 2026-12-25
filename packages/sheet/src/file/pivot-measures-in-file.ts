import { counted, labelKey } from './pivot-cache.ts'
import type { Scalar } from '../model/cell.ts'
import type { ColumnKey } from '../model/ids.ts'
import { element, type Element } from '@office/ooxml'
import type { Pivot } from '../model/sheet-parts.ts'

export const sorts: ReadonlyMap<Pivot['rowOrder'], 'descending' | 'ascending'> = new Map([
  ['largest', 'descending'],
  ['smallest', 'ascending'],
])
export const firstMeasure = (): Element =>
  element('autoSortScope', {}, [
    element('pivotArea', { dataOnly: 0, outline: 0, fieldPosition: 0 }, [
      counted('references', [
        element('reference', { field: 4294967294, count: 1, selected: 0 }, [element('x', { v: 0 })]),
      ]),
    ]),
  ])

export const nativeAggregate = (aggregate: Pivot['aggregate']): string =>
  aggregate === 'countNumbers' ? 'countNums' : aggregate

export const nativeShares: ReadonlyMap<Pivot['showAs'], string> = new Map([
  ['shareOfRow', 'percentOfRow'],
  ['shareOfColumn', 'percentOfCol'],
  ['shareOfTotal', 'percentOfTotal'],
])
const percent = 10
export const measureShown = (showAs: Pivot['showAs']): Readonly<Record<string, string | number>> => {
  const shown = nativeShares.get(showAs)
  return shown === undefined ? {} : { showDataAs: shown, baseField: 0, baseItem: 0, numFmtId: percent }
}
interface Members {
  readonly values: readonly Scalar[]
}
export function itemsInFile(
  dictionary: Members | undefined,
  shown: readonly number[],
  column: ColumnKey,
  { filter }: Pick<Pivot, 'filter'>,
): Element {
  const there = new Set(shown),
    chosen = filter?.column === column ? new Set(filter.members.map(labelKey)) : undefined
  const rest = (dictionary?.values ?? []).flatMap((value, x) =>
    there.has(x)
      ? []
      : [element('item', { h: chosen === undefined || chosen.has(labelKey(value)) ? undefined : 1, x })],
  )
  return counted('items', [...shown.map((x) => element('item', { x })), ...rest, element('item', { t: 'default' })])
}
