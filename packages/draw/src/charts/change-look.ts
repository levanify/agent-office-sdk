import { sizedBubbles, type BubbleSizing } from './bubble-size.ts'
import { withAreaBlanks, type AreaBlanks } from './area-blanks.ts'
import { each, isRefusal, refuse, type Refusal } from '@office/core'
import { child, element, type Element } from '@office/ooxml'
import { value } from './assembled.ts'
import { clustered, isRound, linesOf, ruleOf, type Chart, type Wrong } from './chart.ts'
import { kindRules } from './chart-rules.data.ts'
import type { ChartSpec, Legend, Name, Plot, SlicePin } from './chart-spec.ts'
import { chartTitle, faint, legendAt, type House } from './defaults.ts'
import { settled } from './derived.ts'
import { branchesIn } from './block-tree.ts'
import { marksLikeRows } from './block-marks.ts'
import { numbersOf } from './block-numbers.ts'
import { ownFinance } from './finance-data.ts'
import { gaugeLegend, withGaugeColours } from './gauge.ts'
import { stockColours, stockKindOf } from './stock.ts'
import { titleWith } from './change-axis.ts'
import { richText, withFill, withLine, withWords, words, type Colour, type WordChange } from './looks.ts'
import { changedSeries, labelsWith, withSeriesLook, type LabelChange } from './change-series-look.ts'

export const retitled =
  (from?: string) =>
  (title: Chart['spec']['title'] & object, text: string): NonNullable<ChartSpec['title']> => ({
    ...title,
    text,
    from,
    rich:
      from === undefined
        ? richText(
            text,
            title.rich === undefined ? title.words : { name: 'c:txPr', attributes: {}, children: title.rich.children },
          )
        : undefined,
    words: from === undefined ? undefined : (title.words ?? styleOf(title.rich)),
  })
const styleOf = (rich: Element | undefined): Element | undefined => {
  const p = child(rich, 'a:p'),
    body = child(rich, 'a:bodyPr'),
    pPr = child(p, 'a:pPr')
  return rich === undefined
    ? undefined
    : element('c:txPr', {}, [
        body ?? element('a:bodyPr'),
        element('a:lstStyle'),
        element('a:p', {}, [pPr, element('a:endParaRPr', { lang: 'en-US' })]),
      ])
}

export interface TextChange {
  readonly title?: Name | null | undefined
  readonly titleWords?: WordChange | undefined
  readonly labels?: LabelChange | null | undefined
  readonly legend?: Legend['side'] | null | undefined
  readonly legendLeavesOut?: readonly number[] | undefined
  readonly legendWords?: WordChange | undefined
  readonly table?: boolean | undefined
}
export function withText(chart: Chart, change: TextChange, house: House): Chart | Refusal<Wrong> {
  const { spec } = chart,
    { finance, plot } = spec,
    from = change.title?.from,
    size = house.size - 1
  const named = titleWith(
    spec.title,
    change.title === null ? null : change.title?.text,
    (text) => (from === undefined ? chartTitle(text, house) : retitled(from)(chartTitle(text, house), text)),
    retitled(from),
  )
  const title =
    named === undefined || change.titleWords === undefined
      ? named
      : named.rich === undefined
        ? { ...named, words: withWords(named.words, change.titleWords) }
        : {
            ...named,
            rich: {
              ...withWords({ name: 'c:txPr', attributes: {}, children: named.rich.children }, change.titleWords),
              name: 'c:rich',
            },
          }
  if (change.table === true && (plot.kind !== 'axes' || plot.groups.some(isRound)))
    return refuse('not_that_kind', 'Only a chart with straight axes can have a table of its data')
  if (change.labels !== undefined && ownFinance(finance) !== undefined)
    return refuse(
      'not_that_kind',
      'The labels of this finance chart show its own numbers. Change one series with setSeries instead',
    )
  if (
    finance?.kind === 'gauge' &&
    (change.legendLeavesOut !== undefined || (finance.parts.bands < 0 && typeof change.legend === 'string'))
  )
    return refuse('not_that_kind', 'The legend of a gauge names all its bands, so it needs bands in the data first')
  const derived = new Set([
      ...spec.straights.map((s) => s.series),
      ...(finance?.kind === 'stacked_totals' ? [finance.total] : []),
    ]),
    { labels } = change
  const labelled =
    labels === undefined
      ? plot
      : [...linesOf(spec), ...(plot.kind === 'dots' ? plot.series : [])]
          .filter((s) => !derived.has(s.number))
          .reduce<Plot>(
            (p, s) =>
              changedSeries({ ...spec, plot: p }, s.number, (x, drawn) => ({
                ...x,
                labels: labelsWith(x.labels, labels, drawn, size),
              })),
            plot,
          )
  const base =
    change.legend === null
      ? undefined
      : change.legend === undefined
        ? spec.legend
        : spec.legend === undefined
          ? {
              ...legendAt(change.legend),
              words: words({ size }),
              leftOut: [
                ...derived,
                ...(finance?.kind === 'bridge' || finance?.kind === 'football_field'
                  ? Object.values(finance.parts).filter((n) => n >= 0)
                  : []),
              ].sort((a, b) => a - b),
            }
          : { ...spec.legend, side: change.legend, layout: undefined }
  const legend =
    base === undefined
      ? undefined
      : {
          ...base,
          leftOut:
            change.legendLeavesOut === undefined
              ? base.leftOut
              : [...new Set(change.legendLeavesOut)].sort((a, b) => a - b),
          words: change.legendWords === undefined ? base.words : withWords(base.words, change.legendWords),
        }
  const table =
    change.table === undefined
      ? spec.table
      : !change.table
        ? undefined
        : (spec.table ??
          element('c:dTable', {}, [
            value('c:showHorzBorder', true),
            value('c:showVertBorder', false),
            value('c:showOutline', false),
            value('c:showKeys', true),
            withLine(withFill(undefined, 'none'), { colour: faint, width: 0.75 }),
          ]))
  return settled({
    ...spec,
    title,
    titleGone: title === undefined,
    legend:
      finance?.kind === 'gauge' && legend !== undefined ? gaugeLegend(legend, finance.dial.values.length) : legend,
    table,
    plot: labelled,
  })
}

export interface StyleChange {
  readonly colours?: readonly Colour[] | undefined
  readonly bubbleSize?: BubbleSizing['bubbleSize'] | undefined
  readonly bubbleScale?: number | undefined
  readonly alignClusterLabels?: boolean | undefined
  readonly gap?: number | undefined
  readonly overlap?: number | undefined
  readonly gridlines?: Colour | undefined
  readonly background?: Colour | undefined
  readonly size?: number | undefined
  readonly font?: string | undefined
  readonly hole?: number | undefined
  readonly slicePin?: SlicePin | null | undefined
  readonly turned?: number | undefined
  readonly areaBlanks?: AreaBlanks | undefined
  readonly blanks?: ChartSpec['blanks'] | undefined
}
export function withStyle(
  chart: Chart,
  change: StyleChange,
  house: House,
  shown: readonly number[],
): Chart | Refusal<Wrong> {
  const { spec } = chart,
    round = spec.plot.kind === 'pie' || spec.plot.kind === 'rings'
  if (change.alignClusterLabels !== undefined && !(spec.plot.kind === 'axes' && spec.plot.groups.some(clustered)))
    return refuse('not_that_kind', 'Align outside labels on clustered bars or columns')
  if (
    change.areaBlanks !== undefined &&
    !(spec.plot.kind === 'axes' && spec.plot.groups.some((g) => g.kind === 'area' && g.stack !== 'none'))
  )
    return refuse('not_that_kind', 'Only a stacked area has whole-stack blank handling')
  if (
    (change.gap !== undefined || change.overlap !== undefined) &&
    !(spec.plot.kind === 'axes' && spec.plot.groups.some((g) => ruleOf(g).element === kindRules.column.element))
  )
    return refuse('not_that_kind', 'Only columns and bars have a gap and an overlap')
  const stock = stockKindOf(spec)
  if (stock !== undefined && change.blanks !== undefined && change.blanks !== 'gap')
    return refuse('not_that_kind', 'In a stock chart, a row that lacks a number is always a gap')
  if (change.hole !== undefined && spec.plot.kind !== 'rings')
    return refuse('not_that_kind', 'Only a doughnut has a hole')
  if (spec.finance?.kind === 'gauge' && (change.turned !== undefined || change.slicePin !== undefined))
    return refuse('not_that_kind', 'A gauge always lies on its flat side')
  if (change.turned !== undefined && !round) return refuse('not_that_kind', 'Only a pie or a doughnut can be turned')
  if (change.gridlines !== undefined && round) return refuse('not_that_kind', 'A pie has no gridlines')
  if (spec.plot.kind === 'blocks' && (change.gridlines !== undefined || change.blanks !== undefined))
    return refuse('not_that_kind', `A ${spec.plot.drawn} has no gridlines, and a blank in it counts as nothing`)
  let { plot } = spec
  if (change.bubbleSize !== undefined || change.bubbleScale !== undefined) {
    if (plot.kind !== 'dots' || !plot.sized) return refuse('not_that_kind', 'Only a bubble chart has bubble sizes')
    plot = sizedBubbles(plot, change.bubbleSize, change.bubbleScale)
  }
  const bars = (kind: string): boolean => kind === 'column' || kind === 'bar'
  if (plot.kind === 'axes')
    plot = {
      ...plot,
      groups: each(plot.groups, (g) =>
        bars(g.kind) ? { ...g, gap: change.gap ?? g.gap, overlap: change.overlap ?? g.overlap } : g,
      ),
    }
  if (stock !== undefined && plot.kind === 'axes' && change.colours !== undefined)
    plot = { ...plot, groups: each(plot.groups, (g) => stockColours(g, change.colours ?? [])) }
  if (plot.kind === 'rings') plot = { ...plot, hole: change.hole ?? plot.hole }
  if (plot.kind === 'pie' || plot.kind === 'rings') {
    const pin = change.slicePin === undefined && change.turned === undefined ? plot.pin : (change.slicePin ?? undefined)
    plot = { ...plot, pin, turned: change.turned ?? plot.turned }
  }
  if (change.gridlines !== undefined && (plot.kind === 'axes' || plot.kind === 'dots')) {
    const grid =
      change.gridlines === 'none'
        ? undefined
        : { look: withLine(undefined, { colour: change.gridlines === 'quiet' ? faint : change.gridlines, width: 0.5 }) }
    plot = { ...plot, first: { ...plot.first, y: { ...plot.first.y, grid } } }
  }
  const look = change.background === undefined ? spec.look : withFill(spec.look, change.background),
    text =
      change.size === undefined && change.font === undefined
        ? spec.words
        : withWords(spec.words, { size: change.size, font: change.font }),
    { colours = [] } = change
  const keptInside =
    change.areaBlanks === undefined ? spec.keptInside : withAreaBlanks(spec.keptInside, change.areaBlanks)
  let next: Chart | Refusal<Wrong> = settled({
    ...spec,
    alignClusterLabels: change.alignClusterLabels ?? spec.alignClusterLabels,
    keptInside,
    plot,
    look,
    words: text,
    blanks: change.blanks ?? spec.blanks,
  })
  if (colours.length === 0 || stock !== undefined) return next
  if (spec.finance?.kind === 'gauge')
    return isRefusal(next) ? next : withGaugeColours(next, spec.finance, colours, house)
  if (round) {
    const { plot: p } = spec,
      keys = p.kind === 'dots' ? [] : p.rows.keys
    for (const s of linesOf(spec))
      if (!isRefusal(next))
        next = withSeriesLook(
          next,
          s.number,
          {
            points: keys.slice(0, Math.max(colours.length, keys.length)).flatMap((key, i) => {
              const colour = colours[i]
              return colour === undefined ? [] : [{ key, colour }]
            }),
          },
          house,
        )
    return next
  }
  if (spec.plot.kind === 'blocks' && spec.plot.drawn !== 'funnel') {
    const { rows, series } = spec.plot,
      { byRow } = branchesIn(spec.plot),
      points = rows.keys.flatMap((key, row) => {
        const colour = colours[byRow[row] ?? -1]
        return colour === undefined ? [] : [{ key, colour }]
      })
    const { number } = series[0],
      { groups } = numbersOf(spec.plot),
      coloured = isRefusal(next) ? next : withSeriesLook(next, number, { points }, house)
    return isRefusal(coloured)
      ? coloured
      : settled({
          ...coloured.spec,
          plot: changedSeries(coloured.spec, number, (s) =>
            'values' in s
              ? { ...s, groups: [...marksLikeRows(s, groups, new Set(points.map((p) => p.key))), ...(s.groups ?? [])] }
              : s,
          ),
        })
  }
  for (const [i, number] of shown.entries()) {
    const colour = colours[i]
    if (colour !== undefined && !isRefusal(next)) next = withSeriesLook(next, number, { colour }, house)
  }
  return next
}
