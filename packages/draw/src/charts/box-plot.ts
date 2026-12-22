import { each, isRefusal, refuse, type Refusal } from '@office/core'
import { makeChart, type Chart, type Wrong } from './chart.ts'
import { noMarker, markerOf } from './defaults.ts'
import { distributionOf } from './distribution.ts'
import { withLine } from './looks.ts'
import type { NewData, NewDots } from './new-data.ts'

export interface BoxOptions {
  readonly median: 'include' | 'exclude'
}
const outliersName = 'Outliers',
  medianName = 'Median'
function mark(text: string, x: readonly number[], y: readonly number[]): NewDots {
  return { name: { text }, x: { values: x }, y: { values: y } }
}
export function boxPoints(data: NewData, options: BoxOptions): NewData | Refusal<'invalid' | 'no_numbers'> {
  const sample = data.kind === 'table' && data.series.length === 1 ? data.series[0] : undefined
  if (sample === undefined) return refuse('invalid', 'Choose one series of observations for a box and whisker plot')
  const report = distributionOf(sample.values.values, options)
  if (isRefusal(report)) return report
  const { low, q1, median, q3, high, outliers } = report.box
  const centre = 1,
    left = 0.75,
    right = 1.25,
    whisker = [centre, centre, 0.875, 1.125]
  return {
    kind: 'dots',
    series: [
      mark('Quartiles', [left, right, right, left, left], [q1, q1, q3, q3, q1]),
      mark(medianName, [left, right], [median, median]),
      mark('Lower whisker', whisker, [q1, low, low, low]),
      mark('Upper whisker', whisker, [q3, high, high, high]),
      ...(outliers.length === 0
        ? []
        : [
            mark(
              outliersName,
              outliers.map(() => centre),
              outliers,
            ),
          ]),
    ],
  }
}
export function boxLines({ spec }: Chart): Chart | Refusal<Wrong> {
  const { plot } = spec
  if (plot.kind !== 'dots') return refuse('invalid', 'Box and whisker snapshots require a scatter chart')
  const series = each(plot.series, (s) => {
    if (s.name?.text === outliersName) return { ...s, marker: markerOf('circle', 6, { theme: 'accent2' }) }
    const median = s.name?.text === medianName
    return {
      ...s,
      marker: noMarker(),
      look: withLine(undefined, { colour: { theme: median ? 'accent2' : 'accent1' }, width: median ? 2.5 : 1.75 }),
    }
  })
  const first = {
    ...plot.first,
    x: { ...plot.first.x, hidden: true, least: 0, most: 2, labels: 'none' as const, grid: undefined },
  }
  return makeChart({ ...spec, legend: undefined, plot: { ...plot, first, series } })
}
