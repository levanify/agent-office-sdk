import { Schema } from 'effect'
import { taking, defineEdit } from '@office/core'
import { chartReasons } from '../../charts/chart.ts'
import type { HasCharts, WritesCharts } from '../../charts/has-charts.ts'
import { ChartAt, ChartPlace } from '../../changing/chart-words.ts'
import { ChartName, copiedChart } from '../../changing/charts-made.ts'
import { asNewChart } from './restore-chart.ts'

export const copyChart = defineEdit<HasCharts<string>, WritesCharts<string>>()({
  ...asNewChart,
  name: 'copyChart',
  refuses: chartReasons,
  says: 'Copy any chart independently, even a read-only chart.',
  input: taking({
    chart: ChartAt,
    to: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(2_000)).annotate({
      description: 'Such as "Slide 4", or "Revenue!H20"',
    }),
    name: Schema.optional(ChartName),
    position: Schema.optional(ChartPlace),
  }),
  resolve: (file, { chart, to, name, position }, context) =>
    copiedChart(
      file,
      chart,
      (old) =>
        file.charts.seat(
          {
            on: to,
            name: name ?? old.name,
            ...(file.kind === 'deck' ? { x: old.x, y: old.y } : {}),
            width: old.width,
            height: old.height,
            ...position,
          },
          context,
        ),
      context,
    ),
  example: { chart: 'Slide 1/Chart 1', to: 'Slide 2' },
})
