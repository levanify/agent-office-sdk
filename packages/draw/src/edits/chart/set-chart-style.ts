import type { SlicePin } from '../../charts/chart-spec.ts'
import { quadrants, sliceAngle } from '../../charts/slice-pin.ts'
import { bubbleSizes } from '../../charts/bubble-size.ts'
import { z } from 'zod'
import { defineEdit, isRefusal, refuse } from '@office/core'
import { withStyle } from '../../charts/change-look.ts'
import { chartReasons } from '../../charts/chart.ts'
import { pointNamed, seriesNamed, shownSeries } from '../../charts/find-in-chart.ts'
import type { HasCharts, WritesCharts } from '../../charts/has-charts.ts'
import { ChartColour } from '../../charts/looks.ts'
import { chartAt, chartStep, hiddenRows } from '../../changing/chart-step.ts'
import { ChartAt, GridLook, PointRef, SeriesRef } from '../../changing/chart-words.ts'
import { asStep } from './put-chart-back.ts'

export const setChartStyle = defineEdit<HasCharts, WritesCharts>()({
  ...asStep,
  name: 'setChartStyle',
  refuses: chartReasons,
  says: 'Style chart colours, bar gaps, grid, background and text size.',
  input: z.strictObject({
    chart: ChartAt,
    colours: z
      .array(ChartColour)
      .min(1)
      .max(255)
      .optional()
      .describe('One for each series in order, or for each slice of a pie'),
    gap: z.int().min(0).max(500).optional().describe('Between groups of bars, in percent of the width of a bar'),
    overlap: z.int().min(-100).max(100).optional(),
    alignClusterLabels: z
      .boolean()
      .optional()
      .describe('Line up outside labels in each cluster. Office positions them individually'),
    bubbleSize: z.enum(bubbleSizes).optional().describe('Encode size by bubble area or diameter'),
    bubbleScale: z.int().min(0).max(300).optional().describe('Scale all bubble diameters by this percentage'),
    gridlines: GridLook.optional(),
    background: z.union([z.literal('none'), ChartColour]).optional(),
    size: z.number().min(1).max(400).optional().describe('The size of the text in points'),
    font: z.string().min(1).max(200).optional(),
    areaBlanks: z
      .enum(['office', 'gap', 'interpolate'])
      .optional()
      .describe(
        'Stacked areas only. Leave a whole-stack gap or interpolate interior blanks before normalization. Office may display blanks as zero.',
      ),
    slicePin: z
      .strictObject({ series: SeriesRef, point: PointRef, endAt: z.literal(quadrants) })
      .nullable()
      .optional()
      .describe('Keep the clockwise end of a slice at 0, 90, 180 or 270 degrees from the top. Use null to release it.'),
    hole: z
      .int()
      .min(0)
      .max(90)
      .optional()
      .describe('Doughnut hole as a percentage of the radius. Zero closes the centre. Office shows a 1% hole'),
    turned: z.int().min(0).max(360).optional().describe('Where the first slice of a pie begins, in degrees'),
    blanks: z.enum(['gap', 'zero', 'joined']).optional().describe('What an empty cell becomes'),
  }),
  resolve: (file, { chart: address, slicePin, ...change }) => {
    const found = chartAt(file, address)
    if (isRefusal(found)) return found
    const { plot } = found.chart.spec
    let pin: SlicePin | null | undefined
    if (slicePin !== undefined) {
      if (plot.kind !== 'pie' && plot.kind !== 'rings')
        return refuse('not_that_kind', 'Only a pie or doughnut has slices')
      if (slicePin === null) pin = null
      else {
        if (change.turned !== undefined) return refuse('invalid', 'Choose a fixed angle or a pinned slice')
        const series = seriesNamed(found.chart, slicePin.series)
        if (isRefusal(series)) return series
        const key = pointNamed(found.chart, series, slicePin.point, hiddenRows(file, found, series.number))
        if (isRefusal(key)) return key
        pin = { series: series.number, key, endAt: slicePin.endAt }
        if (sliceAngle(plot, pin) === undefined) return refuse('invalid', 'Choose a visible slice with a nonzero value')
      }
    }
    const next = withStyle(
      found.chart,
      { ...change, slicePin: pin },
      found.house,
      shownSeries(found.chart.spec).map((s) => s.number),
    )
    return isRefusal(next) ? next : chartStep(found, next)
  },
  example: { chart: 'Slide 1/Chart 1', colours: [{ theme: 'accent1' }, { theme: 'accent2' }], gap: 60 },
})
