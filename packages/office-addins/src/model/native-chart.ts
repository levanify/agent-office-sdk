import { Result, Schema } from 'effect'
import { readAs, refuse } from '@office/core'
import type { ChartKind } from '@office/draw'
import type { Selection } from './selection.ts'

interface NativeChoice {
  readonly kind: ChartKind
  readonly title: string
}
export const registered = Schema.Literals([
  'ColumnClustered',
  'ColumnStacked',
  'ColumnStacked100',
  'BarClustered',
  'BarStacked',
  'BarStacked100',
  'Line',
  'Area',
  'AreaStacked',
  'AreaStacked100',
  'Pie',
  'Doughnut',
  'XYScatter',
  'Bubble',
])
export type NativeType = typeof registered.Type
export const nativeCharts: Readonly<Record<NativeType, NativeChoice>> = Object.freeze({
  ColumnClustered: Object.freeze({ kind: 'column', title: 'column' }),
  ColumnStacked: Object.freeze({ kind: 'stacked_column', title: 'stacked column' }),
  ColumnStacked100: Object.freeze({ kind: 'percent_column', title: '100% stacked column' }),
  BarClustered: Object.freeze({ kind: 'bar', title: 'bar' }),
  BarStacked: Object.freeze({ kind: 'stacked_bar', title: 'stacked bar' }),
  BarStacked100: Object.freeze({ kind: 'percent_bar', title: '100% stacked bar' }),
  Line: Object.freeze({ kind: 'line', title: 'line' }),
  Area: Object.freeze({ kind: 'area', title: 'area' }),
  AreaStacked: Object.freeze({ kind: 'stacked_area', title: 'stacked area' }),
  AreaStacked100: Object.freeze({ kind: 'percent_area', title: '100% stacked area' }),
  Pie: Object.freeze({ kind: 'pie', title: 'pie' }),
  Doughnut: Object.freeze({ kind: 'doughnut', title: 'doughnut' }),
  XYScatter: Object.freeze({ kind: 'scatter', title: 'scatter' }),
  Bubble: Object.freeze({ kind: 'bubble', title: 'bubble' }),
})

export const nativeType = (name: string) => Result.getOrUndefined(readAs(registered, name))

export function checkNative(type: NativeType, snapshot: Selection) {
  const rows = snapshot.rows
  if (!rows.some((row) => row.some((cell) => cell.kind === 'number')))
    return refuse('invalid', 'Include a number to chart.')
  if (type === 'Pie' && snapshot.fields.length > 2)
    return refuse('invalid', 'Select a single pie series and its labels.')
  if (type !== 'XYScatter' && type !== 'Bubble') return undefined
  const width = type === 'Bubble' ? 3 : 2
  const first = rows[0]?.every((cell) => cell.kind === 'text') ? 1 : 0
  if (snapshot.fields.length !== width || snapshot.hiddenColumns.some(Boolean))
    return refuse('invalid', 'Select visible X, Y and, for bubbles, size columns.')
  for (let index = first; index < rows.length; index++) {
    const row = rows[index]
    if (!row || row.some((cell) => cell.kind !== 'number') || snapshot.hiddenRows[index])
      return refuse('invalid', 'Include a visible numeric coordinate in each role.')
    const size = row[2]
    if (type === 'Bubble' && (size?.kind !== 'number' || size.value <= 0))
      return refuse('invalid', 'Use positive bubble sizes.')
  }
  return undefined
}
