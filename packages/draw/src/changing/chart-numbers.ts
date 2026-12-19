import { isRefusal } from '@office/core'
import type { Value } from '../charts/chart-spec.ts'
import type { HasCharts } from '../charts/has-charts.ts'
import { chartAt, dataOf } from './chart-step.ts'
import { heldData } from './linked-charts.ts'

const said = (name: string | undefined, values: readonly Value[]): string => [name, values.filter((v) => v !== null).join(', ')].filter((x) => x !== undefined && x !== '').join(' ')
export function chartNumbers(file: HasCharts, at: string): readonly string[] {
  const found = chartAt(file, at)
  if (isRefusal(found)) return ['The numbers of a chart']
  const { data } = heldData(dataOf(found).spec)
  return data.kind === 'dots' ? data.series.map((s) => said(s.name?.text, s.x.values.flatMap((x, i) => [x, s.y.values[i] ?? null, ...(s.size === undefined ? [] : [s.size.values[i] ?? null])]))) : data.series.map((s) => said(s.name?.text, s.values.values))
}
