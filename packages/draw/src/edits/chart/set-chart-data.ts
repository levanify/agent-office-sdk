import { z } from 'zod'
import { rankedCategories } from '../../charts/pareto.ts'
import { defineEdit, isRefusal } from '@office/core'
import { numbersFault } from '../../charts/block-rules.ts'
import { withData } from '../../charts/change-data.ts'
import { stockData, stockKindOf } from '../../charts/stock.ts'
import { chartReasons } from '../../charts/chart.ts'
import type { HasCharts, WritesCharts } from '../../charts/has-charts.ts'
import { WholeChartSource, gather } from '../../changing/chart-source.ts'
import { chartAt, chartStep, dataOf, linksOf, newLinks, oldLinks } from '../../changing/chart-step.ts'
import { feeding, keyedData, numbersGiven } from '../../changing/linked-charts.ts'
import { ChartAt } from '../../changing/chart-words.ts'
import { asStep } from './put-chart-back.ts'

export const setChartData = defineEdit<HasCharts, WritesCharts>()({
  ...asStep,
  name: 'setChartData',
  refuses: chartReasons,
  says: 'Replace data. Keep named row marks. Pareto needs one series.',
  input: z.strictObject({ chart: ChartAt, data: WholeChartSource }),
  resolve: (file, input, context) => {
    const found = chartAt(file, input.chart)
    if (isRefusal(found)) return found
    const gathered = gather(file.charts, context, input.data, found.at, stockKindOf(found.chart.spec))
    if (isRefusal(gathered)) return gathered
    const original = dataOf(found),
      pareto = original.spec.pareto
    const inPlace = gathered.data.kind === 'table' ? stockData(original.spec, gathered.data) : gathered.data
    if (isRefusal(inPlace)) return inPlace
    const placed = numbersGiven(original.spec, inPlace),
      numbers = gathered.data.series.map((s) => placed[inPlace.series.findIndex((own) => own === s)] ?? -1),
      links = feeding(gathered.links, numbers)
    const keyed = keyedData(original.spec, { data: gathered.data, numbers }, linksOf(file, found.at), links)
    if (isRefusal(keyed)) return keyed
    const data = pareto === undefined ? keyed : rankedCategories(keyed, pareto)
    if (isRefusal(data)) return data
    const next = withData(original, data, found.house, found.source)
    if (isRefusal(next)) return next
    return (
      numbersFault(next.spec) ??
      chartStep(found, next, [...oldLinks(file, found.at), ...newLinks(links)], 'all_numbers')
    )
  },
  example: {
    chart: 'Slide 1/Chart 1',
    data: { labels: ['2024', '2025'], series: [{ name: 'Revenue', values: [112, 131] }] },
  },
})
