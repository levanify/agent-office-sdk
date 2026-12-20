import { bubbleSizes } from '../../charts/bubble-size.ts'
import { z } from 'zod'
import { defineEdit, isRefusal } from '@office/core'
import { withStyle } from '../../charts/change-look.ts'
import { chartReasons } from '../../charts/chart.ts'
import { shownSeries } from '../../charts/find-in-chart.ts'
import type { HasCharts, WritesCharts } from '../../charts/has-charts.ts'
import { ChartColour } from '../../charts/looks.ts'
import { chartAt, chartStep } from '../../changing/chart-step.ts'
import { ChartAt, GridLook } from '../../changing/chart-words.ts'
import { asStep } from './put-chart-back.ts'

export const setChartStyle = defineEdit<HasCharts, WritesCharts>()({
  ...asStep, name: 'setChartStyle', refuses: chartReasons, says: 'Sets the colours, the gaps between bars, the gridlines, the background and the size of the text of a chart',
  input: z.strictObject({
    chart: ChartAt, colours: z.array(ChartColour).min(1).max(255).optional().describe('One for each series in order, or for each slice of a pie'), gap: z.int().min(0).max(500).optional().describe('Between groups of bars, in percent of the width of a bar'), overlap: z.int().min(-100).max(100).optional(),
    bubbleSize: z.enum(bubbleSizes).optional().describe('Encode size by bubble area or diameter'),
    bubbleScale: z.int().min(0).max(300).optional().describe('Scale all bubble diameters by this percentage'),
    gridlines: GridLook.optional(), background: z.union([z.literal('none'), ChartColour]).optional(), size: z.number().min(1).max(400).optional().describe('The size of the text in points'), font: z.string().min(1).max(200).optional(),
    areaBlanks: z.enum(['office', 'gap', 'interpolate']).optional().describe('Stacked areas only. Leave a whole-stack gap or interpolate interior blanks before normalization. Office may display blanks as zero.'),
    hole: z.int().min(1).max(90).optional(), turned: z.int().min(0).max(360).optional().describe('Where the first slice of a pie begins, in degrees'), blanks: z.enum(['gap', 'zero', 'joined']).optional().describe('What an empty cell becomes'),
  }),
  resolve: (file, { chart: address, ...change }) => {
    const found = chartAt(file, address)
    if (isRefusal(found)) return found
    const next = withStyle(found.chart, change, found.house, shownSeries(found.chart.spec).map((s) => s.number))
    return isRefusal(next) ? next : chartStep(found, next)
  },
  example: { chart: 'Slide 1/Chart 1', colours: [{ theme: 'accent1' }, { theme: 'accent2' }], gap: 60 },
})
