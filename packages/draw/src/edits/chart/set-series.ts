import { z } from 'zod'
import { defineEdit, isRefusal, refuse, type Context, type Refusal } from '@office/core'
import { plainChartKinds, withKind } from '../../charts/change-kind.ts'
import { withSeriesKind } from '../../charts/change-series-kind.ts'
import { withSeriesLook, type PointChange } from '../../charts/change-series-look.ts'
import type { Analysis } from '../../charts/series-analysis.ts'
import { chartReasons, linesOf, seriesOf, type Chart } from '../../charts/chart.ts'
import { groupKinds, lineBlanks } from '../../charts/chart-spec.ts'
import { pointNamed, seriesNamed, shownSeries } from '../../charts/find-in-chart.ts'
import type { HasCharts, WritesCharts } from '../../charts/has-charts.ts'
import { ChartColour, ColourOrNone } from '../../charts/looks.ts'
import { ChartSource, Gathering, Values, gather, nameFrom } from '../../changing/chart-source.ts'
import {
  chartAt,
  chartStep,
  dataOf,
  hiddenRows,
  newLinks,
  oldLinks,
  type ChartReason,
} from '../../changing/chart-step.ts'
import { feeding } from '../../changing/linked-charts.ts'
import { linksInKind, linksWithout } from '../../changing/links-after.ts'
import { ChartAt, LabelLook, LineLook, PointRef, SeriesRef } from '../../changing/chart-words.ts'
import { fitKinds } from '../../charts/trend-lines.ts'
import { asStep } from './put-chart-back.ts'

const Size = z.number().nonnegative()
const Amounts = z.array(Size).min(1).max(100000)
const FadeInput = z
  .strictObject({ to: ChartColour, angle: z.number().min(0).max(359).optional() })
  .nullable()
  .optional()
  .describe('Fades from its colour to another. 90 degrees, downwards, when left out')
const Point = z.strictObject({
  point: PointRef,
  colour: ColourOrNone.nullable().optional(),
  fade: FadeInput,
  label: z
    .union([z.string().max(2_000), LabelLook])
    .nullable()
    .optional()
    .describe('Label text or style. null removes it'),
  apart: z.int().min(0).max(400).optional().describe('Pie slice offset'),
})
export const SeriesErrors = z.union([
  z.strictObject({ plus: Amounts, minus: Amounts }),
  z.strictObject({ fixed: Size }),
  z.strictObject({ percent: Size }),
])
const FitInput = z.union([
  z.enum(fitKinds),
  z.strictObject({
    kind: z.enum(fitKinds),
    order: z.int().min(2).max(6).optional().describe('Polynomial only. 2 when left out'),
    over: z.int().min(2).max(255).optional().describe('Points in a moving average. 2 when left out'),
    name: z.string().min(1).max(255).optional(),
    ...LineLook.shape,
  }),
])
export const SeriesInput = z.strictObject({
  chart: ChartAt,
  series: z.union([z.literal('all'), SeriesRef]).describe('Name, number or all'),
  name: z.string().max(2_000).nullable().optional(),
  kind: z.enum(plainChartKinds).optional().describe('Use column, line or area for one series'),
  data: ChartSource.optional().describe('Kind changes only. Supply x/y for scatter, labels to leave it'),
  mayLose: z.boolean().optional().describe('Allow kind change to drop fits, error bars and gap overrides'),
  axis: z.enum(['first', 'second']).optional(),
  ...LineLook.shape,
  colour: ColourOrNone.optional(),
  fade: FadeInput,
  markers: z.enum(['none', 'circle', 'square', 'diamond', 'triangle', 'dash', 'x', 'plus', 'star']).optional(),
  markerSize: z.int().min(2).max(72).optional(),
  smooth: z.boolean().optional(),
  lineBlanks: z
    .enum(lineBlanks)
    .nullable()
    .optional()
    .describe('One unstacked line. null and Office use chart setting.'),
  fit: FitInput.nullable().optional().describe('Adds a trend line of that kind or changes it. null removes them all'),
  errors: SeriesErrors.nullable().optional(),
  labels: LabelLook.nullable().optional(),
  labelTexts: Values.nullable().optional().describe('Point labels or their cells'),
  points: z.array(Point).min(1).max(1_000).optional(),
})
type Errors = z.infer<typeof SeriesInput>['errors'] | { readonly plusRange: string; readonly minusRange: string }
type Request = Omit<z.infer<typeof SeriesInput>, 'errors'> & { readonly errors?: Errors }
function errorBars(to: Gathering, errors: Errors): Analysis['errors'] | Refusal<ChartReason> {
  if (!errors || !('plusRange' in errors)) return errors
  const plus = to.values(errors.plusRange)
  if (isRefusal(plus)) return plus
  const minus = to.values(errors.minusRange)
  if (isRefusal(minus)) return minus
  const up = Amounts.safeParse(plus.values),
    down = Amounts.safeParse(minus.values)
  if (
    plus.from === undefined ||
    minus.from === undefined ||
    !up.success ||
    !down.success ||
    plus.cells?.waits ||
    minus.cells?.waits
  )
    return refuse('invalid', 'Both error ranges must contain a nonnegative number for each point')
  return { plus: up.data, minus: down.data, ranges: { plus: plus.from, minus: minus.from } }
}
export const seriesChange = {
  ...asStep,
  refuses: chartReasons,
  says: 'Set series style, axis, fit, errors or individual points',
  resolve: (file: HasCharts, input: Request, context: Context) => {
    const found = chartAt(file, input.chart)
    if (isRefusal(found)) return found
    const moves =
        input.name !== undefined ||
        input.labelTexts !== undefined ||
        input.data !== undefined ||
        input.kind !== undefined,
      all = input.series === 'all',
      first = moves ? dataOf(found) : found.chart
    const target = all ? undefined : seriesNamed(first, input.series),
      to = new Gathering(file.charts, context, {}, found.at)
    if (isRefusal(target)) return target
    if (all && input.name !== undefined) return refuse('invalid', 'All series cannot have one name')
    const gathered =
      input.data === undefined
        ? undefined
        : gather(
            file.charts,
            context,
            input.data.series === undefined && input.data.range === undefined && input.data.points === undefined
              ? { ...input.data, series: [{ values: [1] }] }
              : input.data,
            found.at,
          )
    if (isRefusal(gathered)) return gathered
    const kinded = (): Chart | Refusal<ChartReason> => {
      const { kind } = input
      if (kind === undefined && input.axis === undefined)
        return input.data === undefined
          ? first
          : refuse('invalid', 'Give "data" here only with a new kind. Use setChartData to change the numbers')
      if (
        target === undefined ||
        (linesOf(first.spec).length === 1 && kind !== undefined && input.axis === undefined)
      ) {
        if (kind === undefined) return refuse('no_first_axis', 'Something has to stay on the first axis')
        return withKind(
          first,
          {
            kind,
            mayLose: input.mayLose,
            dots: gathered?.data.kind === 'dots' ? gathered.data.series : undefined,
            labels:
              gathered?.data.kind === 'table' && gathered.data.labels.kind !== 'none'
                ? gathered.data.labels
                : undefined,
          },
          found.house,
          found.source,
        )
      }
      const own = groupKinds.find((k) => k === kind)
      return kind !== undefined && own === undefined
        ? refuse(
            'kinds_cannot_mix',
            `One series cannot become ${kind.replace('_', ' ')}. Give "series": "all" to change the whole chart`,
          )
        : withSeriesKind(first, target.number, { kind: own, on: input.axis }, input.mayLose)
    }
    const name = input.name === undefined || input.name === null ? input.name : nameFrom(to, input.name),
      texts =
        input.labelTexts === undefined || input.labelTexts === null ? input.labelTexts : to.values(input.labelTexts)
    if (isRefusal(name)) return name
    if (isRefusal(texts)) return texts
    const errors = errorBars(to, input.errors)
    if (isRefusal(errors)) return errors
    const cells =
      texts === undefined || texts === null
        ? texts
        : { texts: texts.values.map((v) => (v === null || v === '' ? null : String(v))), from: texts.from }
    let next = kinded()
    if (isRefusal(next)) return next
    const labels = cells === undefined ? input.labels : { ...input.labels, cells },
      looks =
        input.lineBlanks !== undefined ||
        input.fit !== undefined ||
        input.errors !== undefined ||
        name !== undefined ||
        labels !== undefined ||
        input.colour !== undefined ||
        input.fade !== undefined ||
        input.width !== undefined ||
        input.dash !== undefined ||
        input.markers !== undefined ||
        input.markerSize !== undefined ||
        input.smooth !== undefined ||
        input.points !== undefined
    const derivedToo = all ? shownSeries(next.spec).map((s) => s.number) : target === undefined ? [] : [target.number]
    if (looks)
      for (const number of derivedToo) {
        const here: Chart = next,
          series = [...linesOf(here.spec), ...(here.spec.plot.kind === 'dots' ? here.spec.plot.series : [])].find(
            (s) => s.number === number,
          ),
          points: PointChange[] = [],
          hidden = input.points === undefined || input.data !== undefined ? undefined : hiddenRows(file, found, number)
        if (series === undefined) continue
        for (const p of input.points ?? []) {
          const key = pointNamed(here, series, p.point, hidden)
          if (isRefusal(key)) return key
          points.push({ key, colour: p.colour, fade: p.fade, label: p.label, apart: p.apart })
        }
        const changed = withSeriesLook(
          here,
          number,
          {
            name,
            lineBlanks: input.lineBlanks,
            fit: input.fit,
            errors,
            colour: input.colour,
            fade: input.fade,
            width: input.width,
            dash: input.dash,
            markers: input.markers,
            markerSize: input.markerSize,
            smooth: input.smooth,
            labels,
            points,
          },
          found.house,
        )
        if (isRefusal(changed)) return changed
        next = changed
      }
    const renewed = gathered?.data.kind === 'dots',
      moved =
        input.kind === undefined || renewed
          ? []
          : linksInKind(file, found.at, first.spec, next.spec, gathered !== undefined, input.mayLose)
    if (isRefusal(moved)) return moved
    const replaced =
      cells === undefined || renewed || moved.length > 0
        ? []
        : linksWithout(file, found.at, new Set(derivedToo), new Set(['texts']))
    return chartStep(found, next, [
      ...(renewed ? oldLinks(file, found.at) : moved),
      ...replaced,
      ...(gathered === undefined
        ? []
        : newLinks(
            feeding(
              gathered.links,
              seriesOf(next.spec).map((s) => s.number),
            ),
          )),
      ...newLinks(to.links),
    ])
  },
} as const
export const setSeries = defineEdit<HasCharts, WritesCharts>()({
  name: 'setSeries',
  ...seriesChange,
  input: SeriesInput,
  example: { chart: 'Slide 1/Chart 1', series: 'Margin', kind: 'line', axis: 'second', colour: { theme: 'accent2' } },
})
