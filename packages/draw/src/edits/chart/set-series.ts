import { z } from 'zod'
import { defineEdit, isRefusal, refuse, type Refusal } from '@office/core'
import { plainChartKinds, withKind, withSeriesKind } from '../../charts/change-kind.ts'
import { withSeriesLook, type PointChange } from '../../charts/change-look.ts'
import { chartReasons, linesOf, type Chart } from '../../charts/chart.ts'
import { groupKinds } from '../../charts/chart-spec.ts'
import { pointNamed, seriesNamed, shownSeries } from '../../charts/find-in-chart.ts'
import type { HasCharts, WritesCharts } from '../../charts/has-charts.ts'
import { ChartColour } from '../../charts/looks.ts'
import { ChartSource, Gathering, Values, gather, nameFrom } from '../../changing/chart-source.ts'
import { chartAt, chartStep, dataOf, newLinks, oldLinks, type ChartReason } from '../../changing/chart-step.ts'
import { ChartAt, LabelLook, PointRef, SeriesRef, wrongColour } from '../../changing/chart-words.ts'
import { asStep } from './put-chart-back.ts'

const Point = z.strictObject({ point: PointRef, colour: ChartColour.nullable().optional(), label: z.union([z.string().max(2_000), LabelLook]).nullable().optional().describe('A text of its own, or how its label looks. null removes the label'), apart: z.number().min(0).max(400).optional().describe('How far a slice of a pie stands out') })
export const setSeries = defineEdit<HasCharts, WritesCharts>()({
  ...asStep, name: 'setSeries', refuses: chartReasons, says: 'Changes one series or all of them: name, kind, first or second axis, colour, line, markers, labels, and single points',
  input: z.strictObject({
    chart: ChartAt, series: z.union([z.literal('all'), SeriesRef]).describe('A name, a number, or "all"'), name: z.string().max(2_000).nullable().optional(),
    kind: z.enum(plainChartKinds).optional().describe('For one series: column, line or area. For "all", any of them'), data: ChartSource.optional().describe('Only with a new kind: x and y for a scatter chart, or labels when a scatter chart becomes another kind'), mayLose: z.boolean().optional().describe('Say true if trend lines and error bars may go when the new kind has none'),
    axis: z.enum(['first', 'second']).optional(), colour: ChartColour.optional(), width: z.number().min(0).max(1_584).optional().describe('Of the line, in points'), dash: z.enum(['solid', 'dash', 'sysDash', 'sysDot', 'dashDot', 'lgDash', 'lgDashDot']).optional(),
    markers: z.enum(['none', 'circle', 'square', 'diamond', 'triangle', 'dash', 'x', 'plus', 'star']).optional(), markerSize: z.int().min(2).max(72).optional(), smooth: z.boolean().optional(),
    labels: LabelLook.nullable().optional(), labelTexts: Values.nullable().optional().describe('A text for each point, or the cells that hold them'), points: z.array(Point).min(1).max(1_000).optional(),
  }),
  resolve: (file, input, context) => {
    const found = chartAt(file, input.chart), wrong = wrongColour(input)
    if (isRefusal(found)) return found
    if (wrong !== undefined) return wrong
    const moves = input.name !== undefined || input.labelTexts !== undefined || input.data !== undefined || input.kind !== undefined, all = input.series === 'all', first = moves ? dataOf(found) : found.chart
    const target = all ? undefined : seriesNamed(first, input.series), to = new Gathering(file.charts, context, {}, found.at)
    if (isRefusal(target)) return target
    if (all && input.name !== undefined) return refuse('invalid', 'All series cannot have one name')
    const gathered = input.data === undefined ? undefined : gather(file.charts, context, input.data.series === undefined && input.data.range === undefined && input.data.points === undefined ? { ...input.data, series: [{ values: [1] }] } : input.data, found.at)
    if (isRefusal(gathered)) return gathered
    const kinded = (): Chart | Refusal<ChartReason> => {
      const { kind } = input
      if (kind === undefined && input.axis === undefined) return input.data === undefined ? first : refuse('invalid', 'Give "data" here only with a new kind. Use setChartData to change the numbers')
      if (target === undefined || linesOf(first.spec).length === 1 && kind !== undefined && input.axis === undefined) {
        if (kind === undefined) return refuse('no_first_axis', 'Something has to stay on the first axis')
        return withKind(first, { kind, mayLose: input.mayLose, dots: gathered?.data.kind === 'dots' ? gathered.data.series : undefined, labels: gathered?.data.kind === 'table' && gathered.data.labels.kind !== 'none' ? gathered.data.labels : undefined }, found.house, found.source)
      }
      const own = groupKinds.find((k) => k === kind)
      return kind !== undefined && own === undefined ? refuse('kinds_cannot_mix', `One series cannot become ${kind.replace('_', ' ')}. Give "series": "all" to change the whole chart`) : withSeriesKind(first, target.number, { kind: own, on: input.axis }, input.mayLose)
    }
    const name = input.name === undefined || input.name === null ? input.name : nameFrom(to, input.name), texts = input.labelTexts === undefined || input.labelTexts === null ? input.labelTexts : to.values(input.labelTexts)
    if (isRefusal(name)) return name
    if (isRefusal(texts)) return texts
    const cells = texts === undefined || texts === null ? texts : { texts: texts.values.map((v) => (v === null || v === '' ? null : String(v))), from: texts.from }
    let next = kinded()
    if (isRefusal(next)) return next
    const labels = cells === undefined ? input.labels : { ...input.labels, cells }, looks = name !== undefined || labels !== undefined || input.colour !== undefined || input.width !== undefined || input.dash !== undefined || input.markers !== undefined || input.markerSize !== undefined || input.smooth !== undefined || input.points !== undefined
    const derivedToo = all ? shownSeries(next.spec).map((s) => s.number) : target === undefined ? [] : [target.number]
    if (looks) for (const number of derivedToo) {
      const here: Chart = next, series = [...linesOf(here.spec), ...(here.spec.plot.kind === 'dots' ? here.spec.plot.series : [])].find((s) => s.number === number), points: PointChange[] = []
      if (series === undefined) continue
      for (const p of input.points ?? []) { const key = pointNamed(here, series, p.point); if (isRefusal(key)) return key; points.push({ key, colour: p.colour, label: p.label, apart: p.apart }) }
      const changed = withSeriesLook(here, number, { name, colour: input.colour, width: input.width, dash: input.dash, markers: input.markers, markerSize: input.markerSize, smooth: input.smooth, labels, points }, found.house)
      if (isRefusal(changed)) return changed
      next = changed
    }
    return chartStep(found, next, gathered === undefined ? newLinks(to.links) : [...(gathered.data.kind === 'dots' ? oldLinks(file, found.at) : []), ...newLinks(gathered.links), ...newLinks(to.links)])
  },
  example: { chart: 'Slide 1/Chart 1', series: 'Margin', kind: 'line', axis: 'second', colour: { theme: 'accent2' } },
})
