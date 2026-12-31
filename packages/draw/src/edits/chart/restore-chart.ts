import { Schema } from 'effect'
import { oneBy, defineInverse, record, refuse, undoWith, type Inverse } from '@office/core'
import { storedChart } from '../../charts/chart-files.ts'
import type { HasCharts, WritesCharts } from '../../charts/has-charts.ts'
import {
  ChartGone,
  ChartHere,
  addHere,
  goneTouches,
  hereTouches,
  putLinks,
  roomFor,
} from '../../changing/chart-step.ts'

const Restored = oneBy('way', [
  record({ way: Schema.Literal('back'), chart: ChartHere }),
  record({ way: Schema.Literal('away'), chart: ChartGone }),
])
type Restored = typeof Restored.Type
function restored(file: WritesCharts, next: Restored): Restored {
  if (next.way === 'back') return { way: 'away', chart: addHere(file, next.chart) }
  const { at, was } = next.chart,
    files = file.charts.files(at),
    seat = file.charts.seatOf(at)
  if (files === undefined || seat === undefined) return { way: 'away', chart: { at, links: [] } }
  const links = putLinks(file, next.chart.links)
  file.charts.take(at, was)
  return { way: 'back', chart: { seat, chart: storedChart(files), links } }
}
export const restoreChart: Inverse<HasCharts, WritesCharts, 'restoreChart', Restored> = defineInverse<
  HasCharts,
  WritesCharts
>()({
  name: 'restoreChart',
  version: 1,
  stored: Restored,
  refuses: ['deleted'],
  touches: (file, next) => (next.way === 'back' ? hereTouches(file, next.chart) : goneTouches(file, next.chart)),
  check: (file, next) =>
    next.way === 'back'
      ? roomFor(file, next.chart)
      : file.charts.files(next.chart.at) === undefined
        ? refuse('deleted', 'That chart is no longer there')
        : undefined,
  apply: (file, next) => undoWith(restoreChart, restored(file, next)),
})
export const asNewChart = {
  version: 1,
  role: 'editor',
  stored: ChartHere,
  touches: hereTouches,
  check: roomFor,
  apply: (file: WritesCharts, chart: ChartHere) => undoWith(restoreChart, restored(file, { way: 'back', chart })),
} as const
