import { z } from 'zod'
import { defineEdit, isRefusal } from '@office/core'
import { withText } from '../../charts/change-look.ts'
import { chartReasons } from '../../charts/chart.ts'
import { seriesNamed } from '../../charts/find-in-chart.ts'
import type { HasCharts, WritesCharts } from '../../charts/has-charts.ts'
import { Gathering, nameFrom } from '../../changing/chart-source.ts'
import { chartAt, chartStep, newLinks } from '../../changing/chart-step.ts'
import { ChartAt, LabelLook, SeriesRef, Words, wrongColour } from '../../changing/chart-words.ts'
import { asStep } from './put-chart-back.ts'

export const setChartText = defineEdit<HasCharts, WritesCharts>()({
  ...asStep, name: 'setChartText', refuses: chartReasons, says: 'Sets the title, the labels of all series, the legend, and the table of numbers below a chart. null removes one of them',
  input: z.strictObject({
    chart: ChartAt, title: z.string().max(2_000).nullable().optional().describe('A text, or = and a cell, such as =Revenue!A1'), titleWords: Words.optional(), labels: LabelLook.nullable().optional(),
    legend: z.enum(['right', 'left', 'top', 'bottom', 'corner']).nullable().optional(), legendLeavesOut: z.array(SeriesRef).max(255).optional(), legendWords: Words.optional(), table: z.boolean().optional(),
  }),
  resolve: (file, { chart: address, title, legendLeavesOut, ...change }, context) => {
    const found = chartAt(file, address), wrong = wrongColour(change)
    if (isRefusal(found)) return found
    if (wrong !== undefined) return wrong
    const to = new Gathering(file.charts, context, {}, found.at), named = title === null || title === undefined ? title : nameFrom(to, title), leftOut: number[] = []
    if (isRefusal(named)) return named
    for (const wanted of legendLeavesOut ?? []) { const series = seriesNamed(found.chart, wanted); if (isRefusal(series)) return series; leftOut.push(series.number) }
    const next = withText(found.chart, { ...change, title: named, legendLeavesOut: legendLeavesOut === undefined ? undefined : leftOut }, found.house)
    return isRefusal(next) ? next : chartStep(found, next, newLinks(to.links))
  },
  example: { chart: 'Slide 1/Chart 1', title: 'Cloud now makes more than half of revenue', legend: 'bottom' },
})
