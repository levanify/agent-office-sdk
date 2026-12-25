import { z } from 'zod'
import { defineEdit, isRefusal } from '@office/core'
import { axisNames, withAxis } from '../../charts/change-axis.ts'
import { retitled } from '../../charts/change-look.ts'
import { chartReasons } from '../../charts/chart.ts'
import type { HasCharts, WritesCharts } from '../../charts/has-charts.ts'
import { chartAt, chartStep } from '../../changing/chart-step.ts'
import { ChartAt, GridLook } from '../../changing/chart-words.ts'
import { asStep } from './put-chart-back.ts'

const Limit = z.number().nullable().optional()
export const setAxis = defineEdit<HasCharts, WritesCharts>()({
  ...asStep,
  name: 'setAxis',
  refuses: chartReasons,
  says: 'Set axis scale, limits, number format, title, unit, labels and grid. Omit to keep, null for auto.',
  input: z.strictObject({
    chart: ChartAt,
    axis: z.enum(axisNames).describe('Scatter uses x/y. second_values is opposite values.'),
    least: Limit.describe('Start. null lets Office fit close values above zero even on columns.'),
    most: Limit,
    every: Limit.describe('Tick interval'),
    minorEvery: Limit,
    log: Limit.describe('Log base, e.g. 10. null resets to linear'),
    format: z.string().min(1).max(255).nullable().optional(),
    title: z.string().max(2_000).nullable().optional(),
    shown: z.boolean().optional(),
    labels: z.enum(['next', 'low', 'high', 'none']).optional().describe('low keeps labels below negative values'),
    backwards: z.boolean().optional(),
    unit: Limit.describe(
      '1000000 for millions. Fixed 100% needs stacked_column or stacked_bar, unit=target, format="0%", shown=true, unitShown=false. Limits in source units.',
    ),
    unitShown: z.boolean().optional(),
    crosses: z
      .union([z.enum(['auto', 'least', 'most']), z.number()])
      .optional()
      .describe('Crossing on other axis'),
    gridlines: GridLook.optional(),
    minorGridlines: GridLook.optional(),
    marks: z.enum(['none', 'in', 'out', 'cross']).optional(),
    turned: z.number().min(-90).max(90).nullable().optional().describe('Label degrees'),
    size: z.number().min(1).max(400).optional(),
    line: GridLook.optional().describe('Colour of the axis line and its marks'),
    lineWidth: z.number().min(0.25).max(20).optional(),
    byDate: z.boolean().optional().describe('true spaces the labels by their dates, false evenly'),
    levels: z.enum(['one', 'all']).optional().describe('Inner labels only or years below quarters'),
    labelEvery: z.int().min(1).max(10_000).nullable().optional().describe('2 for alternate labels'),
  }),
  resolve: (file, { chart: address, axis, ...change }) => {
    const found = chartAt(file, address)
    if (isRefusal(found)) return found
    const next = withAxis(found.chart, axis, change, found.house, retitled())
    return isRefusal(next) ? next : chartStep(found, next)
  },
  example: { chart: 'Slide 1/Chart 1', axis: 'values', least: 0, most: 400, format: '#,##0' },
})
