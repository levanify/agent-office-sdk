import { seriesOf } from './chart.ts'
import { isStock, type ChartSpec } from './chart-spec.ts'
import { derivedNumbers } from './derived.ts'

export interface SeriesSteps {
  readonly earlier: number | undefined
  readonly later: number | undefined
}
export function seriesSteps(spec: ChartSpec): ReadonlyMap<number, SeriesSteps> {
  const fixed = derivedNumbers(spec)
  const groups =
    spec.plot.kind === 'axes' ? spec.plot.groups.filter((g) => !isStock(g.kind)).map((g) => g.series) : [seriesOf(spec)]
  const steps = new Map<number, SeriesSteps>()
  for (const group of groups) {
    const free = group.filter((s) => !fixed.has(s.number))
    for (const [i, s] of free.entries()) {
      steps.set(s.number, { earlier: i === 0 ? undefined : i, later: i === free.length - 1 ? undefined : i + 2 })
    }
  }
  return steps
}
