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
    axis: z
      .enum(axisNames)
      .describe(
        '"labels" and "values", or "x" and "y" in a scatter chart. "second_values" is the axis on the other side',
      ),
    least: Limit.describe(
      'Where the axis starts. null lets Office choose: then it starts above zero when the numbers lie close together, also under columns',
    ),
    most: Limit,
    every: Limit.describe('The step between two numbers'),
    minorEvery: Limit,
    log: Limit.describe('The base of a log scale, such as 10. null for an ordinary scale'),
    format: z.string().min(1).max(255).nullable().optional(),
    title: z.string().max(2_000).nullable().optional(),
    shown: z.boolean().optional(),
    labels: z
      .enum(['next', 'low', 'high', 'none'])
      .optional()
      .describe('"low" keeps the labels below the chart when there are negative numbers'),
    backwards: z.boolean().optional(),
    unit: Limit.describe(
      '1000000 shows the numbers in millions. For a fixed 100% target use stacked_column or stacked_bar, unit equal to the target, format "0%", shown true and unitShown false. Limits stay in source units',
    ),
    unitShown: z.boolean().optional(),
    crosses: z
      .union([z.enum(['auto', 'least', 'most']), z.number()])
      .optional()
      .describe('Where on the other axis this one stands'),
    gridlines: GridLook.optional(),
    minorGridlines: GridLook.optional(),
    marks: z.enum(['none', 'in', 'out', 'cross']).optional(),
    turned: z.number().min(-90).max(90).nullable().optional().describe('Degrees that the labels are turned'),
    size: z.number().min(1).max(400).optional(),
    levels: z
      .enum(['one', 'all'])
      .optional()
      .describe('Show only the inner level of labels, or also the years under the quarters'),
    labelEvery: z.int().min(1).max(10_000).nullable().optional().describe('2 shows every second label'),
  }),
  resolve: (file, { chart: address, axis, ...change }) => {
    const found = chartAt(file, address)
    if (isRefusal(found)) return found
    const next = withAxis(found.chart, axis, change, found.house, retitled())
    return isRefusal(next) ? next : chartStep(found, next)
  },
  example: { chart: 'Slide 1/Chart 1', axis: 'values', least: 0, most: 400, format: '#,##0' },
})
