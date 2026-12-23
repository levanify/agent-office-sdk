import { sizedBubbles, type BubbleSizing } from './bubble-size.ts'
import { withAnalysis, type Analysis } from './series-analysis.ts'
import { withAreaBlanks, type AreaBlanks } from './area-blanks.ts'
import { each, isRefusal, refuse, type Refusal } from '@office/core'
import { child, element, type Element } from '@office/ooxml'
import { put, value } from './assembled.ts'
import { clustered, drawnAs, isRound, linesOf, ruleOf, type Chart, type Wrong } from './chart.ts'
import { contentWords, kindRules, limits, placeWords, type Drawn } from './chart-rules.data.ts'
import type {
  CellTexts,
  ChartSpec,
  Dots,
  LabelContent,
  LabelPlace,
  Labels,
  Legend,
  Line,
  Name,
  Plot,
  PointLabel,
  PointStyle,
  SlicePin,
} from './chart-spec.ts'
import { asColourElement, markerPainted, paintedWith } from './convert-series.ts'
import {
  chartTitle,
  faint,
  legendAt,
  markerOf,
  noMarker,
  plainLabels,
  seriesColour,
  seriesKept,
  type House,
} from './defaults.ts'
import { settled } from './derived.ts'
import { titleWith } from './change-axis.ts'
import { richText, withFill, withLine, withWords, words, type Colour, type DashName, type WordChange } from './looks.ts'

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

export interface LabelChange {
  readonly shows?: readonly LabelContent[] | undefined
  readonly place?: LabelPlace | undefined
  readonly format?: string | null | undefined
  readonly separator?: string | undefined
  readonly words?: WordChange | undefined
  readonly cells?: CellTexts | null | undefined
}
export function labelsWith(
  before: Labels | undefined,
  change: LabelChange | null,
  drawn: Drawn,
  size: number,
): Labels | undefined {
  if (change === null) return undefined
  const rule = kindRules[drawn],
    own = before === undefined || before.gone ? plainLabels(rule.usual, { words: words({ size }) }) : before
  const cells = change.cells === null ? undefined : (change.cells ?? own.cells),
    place = change.place ?? own.place
  return {
    ...own,
    gone: false,
    cells,
    shows:
      change.shows ??
      (change.cells === undefined || change.cells === null
        ? own.shows.length === 0 && own.cells !== undefined && change.cells === null
          ? ['value']
          : own.shows
        : before === undefined
          ? []
          : own.shows),
    place,
    format:
      change.format === undefined
        ? change.shows?.includes('value') === true && before !== undefined && !own.shows.includes('value')
          ? undefined
          : own.format
        : change.format === null
          ? undefined
          : { code: change.format, linked: false },
    separator: change.separator ?? own.separator,
    words: change.words === undefined ? own.words : withWords(own.words, change.words),
    points:
      change.shows === undefined && change.place === undefined
        ? own.points
        : own.points.map((p) => pointFollowing(p, change)),
  }
}
const pointFollowing = (p: PointLabel, change: LabelChange): PointLabel =>
  p.gone === true || p.tint !== undefined
    ? p
    : {
        key: p.key,
        parts: p.parts.flatMap((e) =>
          e.name === 'c:dLblPos' && change.place !== undefined
            ? [value('c:dLblPos', placeWords.get(change.place) ?? 'ctr')]
            : [e],
        ),
      }

export interface PointChange {
  readonly key: number
  readonly colour?: Colour | null | undefined
  readonly label?: string | LabelChange | null | undefined
  readonly apart?: number | undefined
}
function pointLabel(
  labels: Labels | undefined,
  key: number,
  change: string | LabelChange | null,
  drawn: Drawn,
  size: number,
): Labels | undefined {
  const base = labels ?? plainLabels(kindRules[drawn].usual, { shows: [] }),
    rest = base.points.filter((p) => p.key !== key)
  if (change === null)
    return labels === undefined ? undefined : { ...base, points: [...rest, { key, gone: true, kept: [] }] }
  const old = base.points.find((p) => p.key === key),
    tint = old?.gone === true ? undefined : old?.tint,
    was = old === undefined || old.gone === true || old.tint !== undefined ? [] : old.parts,
    text = typeof change === 'string' ? change : undefined,
    more: LabelChange = typeof change === 'string' ? {} : change
  const own =
      was.find((e) => e.name === 'c:txPr') ??
      (tint === undefined ? (base.words ?? words({ size })) : withWords(base.words, { colour: { theme: tint } })),
    styled = more.words === undefined ? own : withWords(own, more.words),
    tx =
      text === undefined
        ? was.find((e) => e.name === 'c:tx' && more.shows === undefined)
        : element('c:tx', {}, [richText(text, styled)])
  const shows =
      more.shows ??
      (was.length > 0
        ? [...contentWords]
            .filter(([, name]) => was.some((e) => e.name === name && e.attributes['val'] === '1'))
            .map(([content]) => content)
        : base.shows.length > 0
          ? base.shows
          : ['value' as const]),
    place = more.place ?? base.place,
    format = more.format ?? base.format?.code
  const parts = [
    was.find((e) => e.name === 'c:layout'),
    tx,
    typeof format === 'string'
      ? element('c:numFmt', {
          formatCode: format,
          sourceLinked: more.format === undefined && base.format?.linked === true,
        })
      : undefined,
    was.find((e) => e.name === 'c:spPr'),
    tx === undefined ? styled : undefined,
    place === undefined ? undefined : value('c:dLblPos', placeWords.get(place) ?? 'ctr'),
    ...[...contentWords].map(([content, name]) => value(name, shows.includes(content))),
    base.separator === undefined ? undefined : element('c:separator', {}, [base.separator]),
  ].filter((e) => e !== undefined)
  return { ...base, points: [...rest, { key, parts }] }
}
function pointStyle(
  points: readonly PointStyle[],
  s: Line | Dots,
  change: PointChange,
  drawn: Drawn,
): readonly PointStyle[] {
  if (change.colour === undefined && change.apart === undefined) return points
  const old = points.find((p) => p.key === change.key)?.parts ?? [],
    rest = points.filter((p) => p.key !== change.key),
    others = old.filter(
      (e) => e.name !== 'c:spPr' && e.name !== 'c:marker' && (change.apart === undefined || e.name !== 'c:explosion'),
    ),
    apart = change.apart === undefined || change.apart === 0 ? [] : [value('c:explosion', change.apart)]
  if (change.colour === undefined || change.colour === null) {
    const kept =
      change.colour === null ? [...others, ...apart] : [...old.filter((e) => e.name !== 'c:explosion'), ...apart]
    return kept.length === 0 ? rest : [...rest, { key: change.key, parts: kept }]
  }
  const colour = asColourElement(change.colour),
    byMarker = kindRules[drawn].stroked || drawn === 'dots'
  if (byMarker) {
    const shown =
        s.marker !== undefined && child(s.marker, 'c:symbol')?.attributes['val'] !== 'none'
          ? s.marker
          : markerOf('circle', 7, change.colour),
      marker =
        markerPainted(
          child(shown, 'c:spPr') === undefined ? put('c:marker', shown, element('c:spPr')) : shown,
          colour,
        ) ?? shown
    return [...rest, { key: change.key, parts: [marker, ...others] }]
  }
  const bars = others.some((e) => e.name === 'c:invertIfNegative') ? [] : seriesKept(drawn)
  return [
    ...rest,
    {
      key: change.key,
      parts: [...bars, ...others, ...apart, paintedWith(old.find((e) => e.name === 'c:spPr') ?? s.look, colour, drawn)],
    },
  ]
}

export interface SeriesLook extends Analysis {
  readonly name?: Name | null | undefined
  readonly colour?: Colour | undefined
  readonly width?: number | undefined
  readonly dash?: DashName | undefined
  readonly markers?: string | undefined
  readonly markerSize?: number | undefined
  readonly smooth?: boolean | undefined
  readonly lineBlanks?: Line['lineBlanks'] | null
  readonly labels?: LabelChange | null | undefined
  readonly points?: readonly PointChange[] | undefined
}
export const changedSeries = (
  spec: ChartSpec,
  number: number,
  change: <S extends Line | Dots>(s: S, drawn: Drawn) => S,
): Plot => {
  const { plot } = spec,
    one = <S extends Line | Dots>(s: S, drawn: Drawn): S => (s.number === number ? change(s, drawn) : s)
  switch (plot.kind) {
    case 'axes':
      return {
        ...plot,
        groups: each(plot.groups, (g) => ({ ...g, series: each(g.series, (s) => one(s, drawnAs(g))) })),
      }
    case 'dots':
      return { ...plot, series: each(plot.series, (s) => one(s, plot.sized ? 'bubble' : 'dots')) }
    case 'pie':
      return { ...plot, shown: one(plot.shown, 'pie'), notShown: plot.notShown.map((s) => one(s, 'pie')) }
    case 'rings':
      return { ...plot, series: each(plot.series, (s) => one(s, 'rings')) }
  }
}
export function withSeriesLook(chart: Chart, number: number, change: SeriesLook, house: House): Chart | Refusal<Wrong> {
  const { spec } = chart,
    size = house.size - 1
  let wrong: Refusal<Wrong> | undefined
  if (
    change.lineBlanks !== undefined &&
    (spec.plot.kind !== 'axes' ||
      !spec.plot.groups.some(
        (g) => g.kind === 'line' && g.stack === 'none' && g.series.some((s) => s.number === number),
      ))
  )
    return refuse('not_that_kind', 'Only an unstacked line can override missing values')
  const plot = changedSeries(spec, number, (s, drawn) => {
    const rule = kindRules[drawn],
      symbols = change.markers !== undefined || change.markerSize !== undefined
    if (symbols && !rule.marker) wrong = refuse('invalid', 'Only lines and scatter points have markers')
    if (change.smooth === true && !rule.smooth) wrong = refuse('invalid', 'Only lines can be smooth')
    if (
      change.markerSize !== undefined &&
      (change.markerSize < limits.markerSize[0] || change.markerSize > limits.markerSize[1])
    )
      wrong = refuse('invalid', 'A marker is between 2 and 72 points')
    const colour = change.colour === undefined ? undefined : asColourElement(change.colour),
      coloured =
        colour === undefined
          ? s.look
          : drawn === 'dots'
            ? child(child(s.look, 'a:ln'), 'a:noFill') === undefined
              ? paintedWith(s.look, colour, 'line')
              : s.look
            : paintedWith(s.look, colour, drawn)
    const lined =
        change.width === undefined && change.dash === undefined
          ? coloured
          : withLine(coloured, { width: change.width, dash: change.dash }),
      shown = colour === undefined ? s.marker : markerPainted(s.marker, colour),
      old = child(shown, 'c:symbol')?.attributes['val']
    const marker = !symbols
      ? shown
      : change.markers === 'none'
        ? noMarker()
        : shown === undefined || old === 'none'
          ? markerOf(change.markers ?? 'circle', change.markerSize ?? 7, change.colour ?? seriesColour(s.number))
          : sizedMarker(shown, change)
    const labels = change.labels === undefined ? s.labels : labelsWith(s.labels, change.labels, drawn, size)
    const allowed =
      spec.finance === undefined &&
      (spec.plot.kind === 'dots'
        ? !spec.plot.sized
        : spec.plot.kind === 'axes' &&
          spec.plot.groups.some(
            (g) => g.stack === 'none' && !isRound(g) && g.series.some((item) => item.number === number),
          ))
    const kept = withAnalysis(
      s.kept,
      change,
      'keys' in s ? s.keys.length : spec.plot.kind === 'axes' ? spec.plot.rows.keys.length : s.values.values.length,
      allowed,
    )
    if (isRefusal(kept)) {
      wrong = kept
      return s
    }
    const marked = {
      ...s,
      ...(change.lineBlanks === undefined ? {} : { lineBlanks: change.lineBlanks ?? undefined }),
      kept,
      look: lined,
      marker,
      smooth: change.smooth ?? s.smooth,
      labels,
      name: change.name === undefined ? s.name : (change.name ?? undefined),
    }
    return (change.points ?? []).reduce(
      (x, p) => ({
        ...x,
        points: pointStyle(x.points, x, p, drawn),
        labels: p.label === undefined ? x.labels : pointLabel(x.labels, p.key, p.label, drawn, size),
      }),
      marked,
    )
  })
  return isRefusal(wrong) ? wrong : settled({ ...spec, plot })
}
const sizedMarker = (marker: Element, change: SeriesLook): Element => {
  const symbol = change.markers === undefined ? marker : put('c:marker', marker, value('c:symbol', change.markers))
  return change.markerSize === undefined ? symbol : put('c:marker', symbol, value('c:size', change.markerSize))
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
  if (change.labels !== undefined && (finance?.kind === 'bridge' || finance?.kind === 'football_field'))
    return refuse(
      'not_that_kind',
      'The labels of this finance chart show its own numbers. Change one series with setSeries instead',
    )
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
  return settled({ ...spec, title, titleGone: title === undefined, legend, table, plot: labelled })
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
  if (change.hole !== undefined && spec.plot.kind !== 'rings')
    return refuse('not_that_kind', 'Only a doughnut has a hole')
  if (change.turned !== undefined && !round) return refuse('not_that_kind', 'Only a pie or a doughnut can be turned')
  if (change.gridlines !== undefined && round) return refuse('not_that_kind', 'A pie has no gridlines')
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
  if (colours.length === 0) return next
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
  for (const [i, number] of shown.entries()) {
    const colour = colours[i]
    if (colour !== undefined && !isRefusal(next)) next = withSeriesLook(next, number, { colour }, house)
  }
  return next
}
