import { counted } from './pivot-cache.ts'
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
