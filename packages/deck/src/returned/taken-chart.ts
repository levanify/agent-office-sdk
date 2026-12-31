import { Schema } from 'effect'
import { UserText } from '@office/core'
import {
  changeBetween,
  isNothing,
  openChart,
  putChartBack,
  setChartData,
  setChartText,
  withoutWorkbookPointer,
  type Chart,
  type ChartFiles,
  type ChartValue,
} from '@office/draw'
import { child, without, type Element } from '@office/ooxml'
import type { DeckReader } from '../model/deck.ts'
import { alike, sameMeaning } from './same-meaning.ts'
import type { TakingOver } from './taking-over.ts'
import { over } from './three-way.ts'

interface SaidSeries {
  readonly name: string | undefined
  readonly values: readonly ChartValue[]
}
interface SaidChart {
  readonly labels: readonly (readonly ChartValue[])[]
  readonly series: readonly SaidSeries[]
  readonly title: string | undefined
  readonly kinds: string
  readonly inRows: boolean
}
function saidBy(chart: Chart | undefined): SaidChart | undefined {
  if (chart === undefined) return undefined
  const { plot, title } = chart.spec,
    said = (s: {
      readonly name?: { readonly text: string } | undefined
      readonly values: { readonly values: readonly ChartValue[] }
    }): SaidSeries => ({ name: s.name?.text, values: s.values.values }),
    common = { title: title?.text }
  switch (plot.kind) {
    case 'axes':
      return {
        ...common,
        labels: plot.rows.labels.levels,
        series: plot.groups.flatMap((g) => g.series.map(said)),
        kinds: plot.groups.map((g) => `${g.kind} ${g.stack} ${g.series.length}`).join(),
        inRows: true,
      }
    case 'pie':
      return {
        ...common,
        labels: plot.rows.labels.levels,
        series: [plot.shown, ...plot.notShown].map(said),
        kinds: 'pie',
        inRows: true,
      }
    case 'rings':
      return { ...common, labels: plot.rows.labels.levels, series: plot.series.map(said), kinds: 'rings', inRows: true }
    case 'blocks':
      return {
        ...common,
        labels: plot.rows.labels.levels,
        series: plot.series.map(said),
        kinds: plot.drawn,
        inRows: true,
      }
    case 'dots':
      return {
        ...common,
        labels: [],
        series: plot.series.flatMap((s) => [
          { name: s.name?.text, values: s.x.values },
          { name: s.name?.text, values: s.y.values },
          { name: undefined, values: s.size?.values ?? [] },
        ]),
        kinds: `dots ${plot.sized}`,
        inRows: false,
      }
  }
}
const opened = (files: ChartFiles): Chart | undefined => {
  const chart = openChart(files)
  return chart.kind === 'editable' ? chart.chart : undefined
}
const asText = (labels: SaidChart['labels']): unknown =>
  labels.map((level) => level.map((v) => (v === null ? '' : String(v))))
const sameNumbers = (a: SaidChart, b: SaidChart): boolean =>
  alike(a.series, b.series, 1e-9) && alike(asText(a.labels), asText(b.labels), 0)
const sameBytes = (a: Uint8Array | undefined, b: Uint8Array | undefined): boolean =>
  a === b || (a !== undefined && b !== undefined && a.length === b.length && a.every((n, i) => n === b[i]))
const alone = (chart: Element): Element => without(withoutWorkbookPointer(chart), 'c:userShapes')

const automaticTitle = 'Chart Title'
const sameTitle = (old: SaidChart, now: SaidChart): boolean =>
  old.title === now.title ||
  (old.title === '' &&
    (now.title === old.series[0]?.name || now.title === now.series[0]?.name || now.title === automaticTitle))
export interface ChartPair {
  readonly at: string
  readonly name: string
  readonly gave: { readonly deck: DeckReader; readonly at: string }
  readonly came: { readonly deck: DeckReader; readonly at: string }
  readonly keepsItAll: boolean
  readonly program: string
}
export function takenChart(taking: TakingOver, { at, name, gave, came, keepsItAll, program }: ChartPair): void {
  const before = gave.deck.charts.files(gave.at),
    after = came.deck.charts.files(came.at),
    mine = taking.work.charts.files(at),
    leftOut = (why: string): void =>
      taking.note(`The chart "${name}" was changed in ${program}, and that change was not taken over. ${why}`)
  if (before === undefined || after === undefined || mine === undefined) {
    if (before !== undefined || after !== undefined) leftOut('It is of a kind that we cannot read')
    return
  }
  const old = saidBy(opened(before)),
    now = saidBy(opened(after)),
    ownBook = mine.workbook !== undefined && after.workbook === undefined,
    changed = old === undefined || now === undefined ? undefined : !sameNumbers(old, now)
  if (changed === true) {
    const linked = taking.work.margin.links.filter((l) => l.kind === 'embeds' && l.at === at)
    if (linked.length > 0) taking.ask(at, 'The numbers of a linked chart were changed in Office')
  }
  if (now !== undefined && old !== undefined && changed === true && (!keepsItAll || ownBook)) {
    const why = !now.inRows
      ? 'Change its points here'
      : taking.request(setChartData, {
          chart: at,
          data: {
            ...(now.labels.length === 0
              ? {}
              : {
                  labels: [...(now.labels[0] ?? [])],
                  ...(now.labels.length === 1
                    ? {}
                    : {
                        outerLabels: now.labels
                          .slice(1)
                          .toReversed()
                          .map((level) => [...level]),
                      }),
                }),
            series: now.series.map((s) => ({
              ...(s.name === undefined ? {} : { name: s.name }),
              values: [...s.values],
            })),
          },
        })
    if (why !== undefined) {
      leftOut(why)
      return
    }
  }
  if (!keepsItAll) {
    if (now === undefined || old === undefined) return
    if (!sameTitle(old, now)) {
      const why = taking.request(setChartText, {
        chart: at,
        title: now.title === undefined || now.title === '' ? null : now.title,
      })
      if (why !== undefined) leftOut(why)
    }
    if (now.kinds !== old.kinds) leftOut('Only its numbers and its title were')
    return
  }
  const files = taking.work.charts.files(at)
  if (files === undefined) return
  const book =
      !sameBytes(before.workbook, after.workbook) && after.workbook !== undefined && mine.workbook !== undefined,
    next: ChartFiles = {
      ...files,
      xml: over(files.xml, alone(before.xml), alone(after.xml)),
      workbook: book ? after.workbook : files.workbook,
    }
  if (after.overlay !== undefined && before.overlay !== undefined && !sameMeaning(before.overlay, after.overlay))
    leftOut('What was drawn on top of it was changed')
  const change = changeBetween(files, next)
  if (isNothing(change)) return
  const links =
      changed === true
        ? taking.work.margin.links.filter((l) => l.kind === 'embeds' && l.at === at).map((l) => ({ id: l.id }))
        : [],
    why = taking.direct(putChartBack, { at: Schema.decodeUnknownSync(UserText)(at), change, links })
  if (why !== undefined) leftOut(why)
}
export const hasChart = (graphic: Element | undefined): boolean =>
  graphic !== undefined && child(graphic, 'a:graphicData')?.attributes['uri']?.includes('chart') === true
