import { taking, defineEdit } from '@office/core'
import {
  asNewChart,
  ChartAt,
  ChartName,
  chartReasons,
  ChartSize,
  copiedChart,
  type HasCharts,
  type WritesCharts,
} from '@office/draw'
import { Schema } from 'effect'
import { Where } from '../../model/targets.ts'

export const copyChart = defineEdit<HasCharts<Where>, WritesCharts<Where>>()({
  ...asNewChart,
  name: 'copyChart',
  refuses: chartReasons,
  says: 'Copies a chart with everything in it, also one that cannot be edited. Changing the copy never changes the original',
  input: taking({ chart: ChartAt, where: Where, name: Schema.optional(ChartName), ...ChartSize.fields }),
  resolve: (file, { chart, where, name, width, height }, context) =>
    copiedChart(
      file,
      chart,
      (old) =>
        file.charts.seat(
          { on: where, name: name ?? old.name, width: width ?? old.width, height: height ?? old.height },
          context,
        ),
      context,
    ),
  example: { chart: 'chart 1', where: 'end' },
})
