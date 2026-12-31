import {
  giving,
  readAs,
  KeptXml,
  UserText,
  isRefusal,
  listOf,
  placeFrom,
  record,
  refuse,
  some,
  type NonEmpty,
  type Refusal,
  type Touch,
} from '@office/core'
import { Result, Schema } from 'effect'
import { withData } from '../charts/change-data.ts'
import { tableFrom } from '../charts/table-from-cells.ts'
import { axisReply } from '../charts/axis-says.ts'
import { ChartChange, changeBetween, marksLostRow, reachOf, withChange } from '../charts/chart-changes.ts'
import {
  StoredChart,
  changedFiles,
  chartFiles,
  openChart,
  type ChartFiles,
  type Replacing,
} from '../charts/chart-files.ts'
import { chartReasons, linesOf, type Chart } from '../charts/chart.ts'
import type { Source } from '../charts/chart-spec.ts'
import type { House } from '../charts/defaults.ts'
import { type CellBlock, ChartSeat, wholeChart, type HasCharts, type WritesCharts } from '../charts/has-charts.ts'
import { withReadableLabels } from '../charts/label-colours.ts'
import { ownData } from '../charts/own-data.ts'
import { Link, LinkId } from '../model/margin.ts'

const LinkChange = record({ id: LinkId, link: Schema.optional(Link) })
export const ChartStep = record({
  at: UserText,
  change: ChartChange,
  links: listOf(LinkChange),
  around: Schema.optional(KeptXml),
})
export type ChartStep = typeof ChartStep.Type
export const ChartHere = record({ seat: ChartSeat, chart: StoredChart, links: listOf(LinkChange) })
export type ChartHere = typeof ChartHere.Type
export const ChartGone = record({ at: UserText, links: listOf(LinkChange), was: Schema.optional(KeptXml) })
export type ChartGone = typeof ChartGone.Type
export type ChartReason = 'invalid' | (typeof chartReasons)[number]

export interface FoundChart {
  readonly at: UserText
  readonly files: ChartFiles
  readonly chart: Chart
  readonly house: House
  readonly onSheet: boolean
  readonly source: Source
  readonly fresh: (files: ChartFiles) => ChartFiles
}
export function chartAt(file: HasCharts, address: string): FoundChart | Refusal<ChartReason> {
  const at = file.charts.find(address)
  if (isRefusal(at)) return at
  const files = wholeChart(file.charts, at)
  if (files === undefined) return refuse('deleted', 'That chart is no longer there')
  const opened = openChart(files),
    onSheet = file.kind === 'sheet'
  if (opened.kind === 'kept')
    return refuse('not_editable', `This chart cannot be edited. ${opened.why}. It can be moved, copied and deleted`)
  return {
    at,
    files,
    chart: opened.chart,
    house: file.charts.house(at),
    onSheet,
    source: onSheet ? { kind: 'placed' } : ownData(opened.chart).spec.source,
    fresh: file.charts.fresh,
  }
}
const rowsShown = ({ spec }: Chart, series: number): readonly number[] =>
  spec.plot.kind === 'dots' ? (spec.plot.series.find((s) => s.number === series)?.keys ?? []) : spec.plot.rows.keys
export function hiddenRows(
  file: HasCharts,
  { at, files: whole, chart, onSheet }: FoundChart,
  series: number,
): ReadonlySet<number> {
  const files = onSheet ? file.charts.files(at) : undefined,
    opened = files === undefined || files === whole ? undefined : openChart(files)
  if (opened?.kind !== 'editable') return new Set()
  const seen = new Set(rowsShown(opened.chart, series))
  return new Set(rowsShown(chart, series).filter((key) => !seen.has(key)))
}
export const dataOf = (found: FoundChart): Chart => (found.onSheet ? found.chart : ownData(found.chart))
export function chartStep(
  found: FoundChart,
  next: Chart,
  links: ChartStep['links'] = [],
  replacing: Replacing = 'a_part',
): ChartStep | Refusal<'would_lose'> {
  const files = changedFiles(
    withReadableLabels(next, found.chart, found.house),
    { files: found.files, chart: found.chart },
    replacing,
  )
  return isRefusal(files) ? files : { at: found.at, change: changeBetween(found.files, found.fresh(files)), links }
}
export function chartFromTable(file: HasCharts, address: string, block: CellBlock): ChartStep | Refusal<ChartReason> {
  const found = chartAt(file, address)
  if (isRefusal(found)) return found
  if (linksOf(file, found.at).length > 0) return refuse('invalid', 'Choose a chart without a link to another file')
  const cells = tableFrom(block, 'columns', address, { heading: true, labels: 1 })
  const data = cells.data.kind === 'table' ? { ...cells.data, keys: cells.rowKeys, byMember: true } : cells.data
  const next = withData(dataOf(found), data, found.house, found.source)
  return isRefusal(next) ? next : chartStep({ ...found, fresh: (files) => files }, next, [], 'all_numbers')
}
export const linksOf = (file: HasCharts, at: string): readonly Link[] =>
  file.margin.links.filter((l) => l.at === at && l.kind === 'embeds')
export const newLinks = (links: readonly Link[]): ChartStep['links'] => links.map((link) => ({ id: link.id, link }))
const Signed = giving({
  links: Schema.Array(giving({ link: Schema.optional(giving({ confirmedBy: Schema.optional(Schema.String) })) })),
})
const Held = Schema.Array(giving({ step: Schema.optional(Signed) })),
  InChanges = giving({ changes: Held }),
  InSteps = giving({ steps: Held }),
  InCharts = giving({ charts: Schema.Array(Signed) })
export function chartSigners(recorded: unknown): readonly string[] {
  const own = readAs(Signed, recorded),
    changes = readAs(InChanges, recorded),
    steps = readAs(InSteps, recorded),
    charts = readAs(InCharts, recorded)
  const inside = [
    ...(Result.isSuccess(changes) ? changes.success.changes : []),
    ...(Result.isSuccess(steps) ? steps.success.steps : []),
  ].flatMap((x) => x.step ?? [])
  return [
    ...(Result.isSuccess(own) ? [own.success] : []),
    ...(Result.isSuccess(charts) ? charts.success.charts : []),
    ...inside,
  ].flatMap((s) => s.links.flatMap((l) => l.link?.confirmedBy ?? []))
}
const Stepped = giving({ step: Schema.Unknown }),
  InAny = giving({
    changes: Schema.optional(Schema.Array(Schema.Unknown)),
    steps: Schema.optional(Schema.Array(Schema.Unknown)),
    charts: Schema.optional(Schema.Array(Schema.Unknown)),
  })
function chartStepsIn(recorded: unknown): readonly ChartStep[] {
  const own = readAs(ChartStep, recorded),
    around = readAs(InAny, recorded)
  if (Result.isSuccess(own)) return [own.success]
  return Result.isSuccess(around)
    ? [...(around.success.changes ?? []), ...(around.success.steps ?? []), ...(around.success.charts ?? [])].flatMap(
        (one) => {
          const held = readAs(Stepped, one),
            step = readAs(ChartStep, Result.isSuccess(held) ? held.success.step : one)
          return Result.isSuccess(step) ? [step.success] : []
        },
      )
    : []
}
export interface ChartInReply {
  readonly whole: ChartFiles
  readonly shown: ChartFiles
  readonly name: string
}
export function chartsIn(file: HasCharts): (at: string) => ChartInReply | undefined {
  return (at) => {
    const whole = wholeChart(file.charts, at),
      shown = file.charts.files(at)
    return whole === undefined || shown === undefined
      ? undefined
      : { whole, shown, name: file.charts.seatOf(at)?.name ?? '' }
  }
}
type ExtraNotes = (before: Chart['spec'], now: Chart['spec']) => readonly string[]
export function chartReplies(
  undo: readonly { readonly recorded: unknown }[],
  find: (at: string) => ChartInReply | undefined,
  extra?: (steps: readonly ChartStep[], ...charts: Parameters<ExtraNotes>) => readonly string[],
): readonly string[] {
  return [
    ...Map.groupBy(
      undo.flatMap((u) => chartStepsIn(u.recorded)),
      (step) => step.at,
    ),
  ].flatMap(([at, steps]) => {
    const found = find(at)
    return found === undefined
      ? []
      : chartReply(
          steps.reduce((files, { change }) => withChange(files, change), found.whole),
          found.shown,
          found.name,
          extra && ((was, is) => extra(steps, was, is)),
        )
  })
}
export function chartReply(before: ChartFiles, now: ChartFiles, name: string, extra?: ExtraNotes): readonly string[] {
  const was = openChart(before),
    is = openChart(now)
  if (was.kind === 'kept' || is.kind === 'kept') return []
  const { finance } = was.chart.spec,
    { plot } = is.chart.spec,
    lostTotals: string[] = []
  if (finance?.kind === 'bridge' && finance.totals.length > 0 && is.chart.spec.finance?.kind !== 'bridge') {
    lostTotals.push('The new chart no longer marks which rows are totals.')
    if (plot.kind !== 'dots') {
      const line = linesOf(is.chart.spec).find((l) => l.number === finance.parts.total)
      const missing = finance.totals
        .map((key) => plot.rows.keys.indexOf(key))
        .filter((i) => i >= 0 && line?.values.values[i] === null)
      if (missing.length > 0)
        lostTotals.push('The new chart has no value at former total rows ' + missing.map((i) => i + 1).join(', ') + '.')
    }
  }
  return [
    ...[...axisReply(was.chart.spec, is.chart.spec), ...lostTotals].map(
      (note) => `${name === '' ? 'The chart' : name}: ${note}`,
    ),
    ...(extra?.(was.chart.spec, is.chart.spec) ?? []),
  ]
}
export const oldLinks = (file: HasCharts, at: string): ChartStep['links'] =>
  linksOf(file, at).map((l) => ({ id: l.id }))

const below = (at: string, rest: string) => placeFrom(rest === '' ? `${at}/chart` : `${at}/chart/${rest}`)
const linkTouches = (links: ChartStep['links']): readonly Touch[] =>
  links.map((l) => ({ writes: placeFrom(l.id), what: 'content' }))
export function stepTouches(_file: HasCharts, step: ChartStep): NonEmpty<Touch> {
  return [
    { uses: placeFrom(step.at), what: 'existence' },
    ...reachOf(step.change).map(({ at, what }): Touch => ({ writes: below(step.at, at), what })),
    ...linkTouches(step.links),
  ]
}
export function checkStep(file: HasCharts, step: ChartStep): Refusal<'deleted' | 'not_editable'> | undefined {
  const files = wholeChart(file.charts, step.at)
  if (files === undefined) return refuse('deleted', 'That chart is no longer there')
  if (marksLostRow(files, step.change))
    return refuse('deleted', 'The point that this changes is no longer in the chart')
  const opened = openChart(withChange(files, step.change))
  return opened.kind === 'kept'
    ? refuse(
        'not_editable',
        `Together with a change that somebody else made, this would no longer be a whole chart. ${opened.why}`,
      )
    : undefined
}
export function putLinks(file: WritesCharts, links: ChartStep['links']): ChartStep['links'] {
  return links.map(({ id, link }) => ({ id, link: file.margin.putLink(id, link) })).reverse()
}
export function applyStep(file: WritesCharts, step: ChartStep): ChartStep {
  const before = wholeChart(file.charts, step.at),
    held = file.charts.held(step.at)
  if (before === undefined || held === undefined) return { at: step.at, change: { xml: [], gone: [] }, links: [] }
  const around = file.charts.put(step.at, withChange(before, step.change), step.around)
  return {
    at: step.at,
    change: changeBetween(wholeChart(file.charts, step.at) ?? before, held),
    links: putLinks(file, step.links),
    ...(around === undefined ? {} : { around }),
  }
}
export function addHere(file: WritesCharts, { seat, chart, links }: ChartHere): ChartGone {
  const was = file.charts.add(seat, chartFiles(chart))
  return { at: seat.at, links: putLinks(file, links), ...(was === undefined ? {} : { was }) }
}
export function hereTouches(file: HasCharts, { seat, links }: ChartHere): NonEmpty<Touch> {
  const gap = file.charts.gapOf?.(seat)
  return [
    { uses: placeFrom(seat.within), what: 'existence' },
    { writes: placeFrom(seat.at), what: 'existence' },
    ...(gap === undefined ? [] : [{ joins: gap }]),
    ...linkTouches(links),
  ]
}
export const roomFor = (file: HasCharts, { seat }: ChartHere): Refusal<'deleted'> | undefined =>
  file.charts.isRoom(seat) ? undefined : refuse('deleted', 'The place for this chart is no longer there')
export const goneTouches = (_file: HasCharts, { at, links }: ChartGone): NonEmpty<Touch> =>
  some<Touch>([{ writes: placeFrom(at), what: 'existence' }, ...linkTouches(links)]) ?? [
    { writes: placeFrom(at), what: 'existence' },
  ]
