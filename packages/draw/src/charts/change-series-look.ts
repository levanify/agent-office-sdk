import { withAnalysis, type Analysis } from './series-analysis.ts'
import { each, isRefusal, refuse, type Refusal } from '@office/core'
import { child, element, withChildren, type Element } from '@office/ooxml'
import { put, value } from './assembled.ts'
import { drawnAs, isRound, type Chart, type Wrong } from './chart.ts'
import { contentWords, kindRules, limits, placeWords, type Drawn } from './chart-rules.data.ts'
import type {
  CellTexts,
  ChartSpec,
  Dots,
  LabelContent,
  LabelPlace,
  Labels,
  Line,
  Name,
  Plot,
  PointLabel,
  PointStyle,
} from './chart-spec.ts'
import { asColourElement, markerPainted, paintedWith, unpainted } from './convert-series.ts'
import { withoutLabelRange } from './remove-label-range.ts'
import { markerOf, noMarker, plainLabels, seriesColour, seriesKept, type House } from './defaults.ts'
import { settled } from './derived.ts'
import { withGaugeLook } from './gauge.ts'
import { stockKindOf } from './stock.ts'
import { fadedWith, type Fade } from './fades.ts'
import { richText, withLine, withWords, words, type Colour, type DashName, type WordChange } from './looks.ts'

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
  const shows: Labels['shows'] =
    change.shows ??
    (change.cells === undefined || change.cells === null
      ? own.shows.length === 0 && own.cells !== undefined && change.cells === null
        ? ['value']
        : own.shows
      : before === undefined
        ? []
        : own.shows)
  const points = change.cells === null ? own.points.map((p) => withoutLabelRange(p, shows)) : own.points
  return {
    ...own,
    gone: false,
    cells,
    shows,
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
      change.shows === undefined && change.place === undefined ? points : points.map((p) => pointFollowing(p, change)),
  }
}
function withoutEmptyWords(
  labels: Labels | undefined,
  cells: CellTexts | null | undefined,
  keys: readonly number[],
): Labels | undefined {
  if (labels === undefined || !cells) return labels
  const cleared = new Set(keys.filter((_, i) => typeof cells.texts[i] !== 'string'))
  return {
    ...labels,
    points: labels.points.map((p) => {
      if (!cleared.has(p.key)) return p
      const bare = withoutLabelRange(p, labels.shows)
      return 'inheritText' in p && 'parts' in bare ? { ...bare, inheritText: true as const } : bare
    }),
  }
}
const pointFollowing = (p: PointLabel, change: LabelChange): PointLabel =>
  p.gone === true || p.tint !== undefined
    ? p
    : {
        ...p,
        parts: p.parts.flatMap((e) =>
          e.name === 'c:dLblPos' && change.place !== undefined
            ? [value('c:dLblPos', placeWords.get(change.place) ?? 'ctr')]
            : [e],
        ),
      }

export interface PointChange {
  readonly key: number
  readonly colour?: Colour | null | undefined
  readonly fade?: Fade | null | undefined
  readonly label?: string | LabelChange | null | undefined
  readonly apart?: number | undefined
}
const restyled = (tx: Element, change: LabelChange['words']): Element =>
  change === undefined
    ? tx
    : withChildren(
        tx,
        tx.children.map((c) => (typeof c !== 'string' && c.name === 'c:rich' ? withWords(c, change) : c)),
      )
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
    point = old === undefined || old.gone === true || old.tint !== undefined ? undefined : old,
    was = point?.parts ?? [],
    text = typeof change === 'string' ? change : undefined,
    more: LabelChange = typeof change === 'string' ? {} : change
  const own =
      was.find((e) => e.name === 'c:txPr') ??
      (tint === undefined ? (base.words ?? words({ size })) : withWords(base.words, { colour: { theme: tint } })),
    styled = more.words === undefined ? own : withWords(own, more.words),
    kept = was.find((e) => e.name === 'c:tx' && more.shows === undefined),
    tx = text === undefined ? kept && restyled(kept, more.words) : element('c:tx', {}, [richText(text, styled)])
  const inheritText =
    text === undefined &&
    more.shows === undefined &&
    base.cells !== undefined &&
    (point === undefined || point.inheritText === true)
  const shows =
      more.shows ??
      (inheritText
        ? base.shows
        : was.length > 0
          ? [...contentWords]
              .filter(([, name]) => was.some((e) => e.name === name && e.attributes['val'] === '1'))
              .map(([content]) => content)
          : base.shows.length > 0
            ? base.shows
            : ['value' as const]),
    placed = was.find((e) => e.name === 'c:dLblPos'),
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
    more.place === undefined && placed !== undefined
      ? placed
      : place === undefined
        ? undefined
        : value('c:dLblPos', placeWords.get(place) ?? 'ctr'),
    ...[...contentWords].map(([content, name]) => value(name, shows.includes(content))),
    base.separator === undefined ? undefined : element('c:separator', {}, [base.separator]),
    tx !== undefined && text === undefined ? was.find((e) => e.name === 'c:extLst') : undefined,
  ].filter((e) => e !== undefined)
  return { ...base, points: [...rest, { key, parts, ...(inheritText ? { inheritText: true as const } : {}) }] }
}
function pointStyle(
  points: readonly PointStyle[],
  s: Line | Dots,
  change: PointChange,
  drawn: Drawn,
): readonly PointStyle[] {
  if (change.colour === undefined && change.apart === undefined && change.fade === undefined) return points
  const old = points.find((p) => p.key === change.key)?.parts ?? [],
    rest = points.filter((p) => p.key !== change.key),
    others = old.filter(
      (e) => e.name !== 'c:spPr' && e.name !== 'c:marker' && (change.apart === undefined || e.name !== 'c:explosion'),
    ),
    apart = change.apart === undefined || change.apart === 0 ? [] : [value('c:explosion', change.apart)]
  if ((change.colour === undefined && change.fade === undefined) || change.colour === null) {
    const kept =
      change.colour === null ? [...others, ...apart] : [...old.filter((e) => e.name !== 'c:explosion'), ...apart]
    return kept.length === 0 ? rest : [...rest, { key: change.key, parts: kept }]
  }
  const was = old.find((e) => e.name === 'c:spPr') ?? s.look,
    isUnpainted = change.colour === 'none',
    ink = isUnpainted ? seriesColour(s.number) : (change.colour ?? seriesColour(s.number)),
    colour = asColourElement(ink),
    byMarker = kindRules[drawn].stroked || drawn === 'dots'
  if (byMarker) {
    const shown =
        s.marker !== undefined && child(s.marker, 'c:symbol')?.attributes['val'] !== 'none'
          ? s.marker
          : markerOf('circle', 7, ink),
      marker =
        markerPainted(
          child(shown, 'c:spPr') === undefined ? put('c:marker', shown, element('c:spPr')) : shown,
          colour,
        ) ?? shown
    const bare = isUnpainted ? put('c:marker', marker, unpainted(child(marker, 'c:spPr'), 'column')) : marker
    return [...rest, { key: change.key, parts: [bare, ...others] }]
  }
  const bars = others.some((e) => e.name === 'c:invertIfNegative') ? [] : seriesKept(drawn)
  return [
    ...rest,
    {
      key: change.key,
      parts: [
        ...bars,
        ...others,
        ...apart,
        fadedWith(
          change.colour === undefined ? was : isUnpainted ? unpainted(was, drawn) : paintedWith(was, colour, drawn),
          change.fade,
          colour,
        ),
      ],
    },
  ]
}

export interface SeriesLook extends Analysis {
  readonly fade?: Fade | null | undefined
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
    case 'blocks':
      return { ...plot, series: each(plot.series, (s) => one(s, plot.drawn)) }
  }
}
export function withSeriesLook(chart: Chart, number: number, change: SeriesLook, house: House): Chart | Refusal<Wrong> {
  const { spec } = chart,
    size = house.size - 1
  if (spec.finance?.kind === 'gauge') return withGaugeLook(chart, spec.finance, number, change, house)
  let wrong: Refusal<Wrong> | undefined
  if (
    change.lineBlanks !== undefined &&
    (spec.plot.kind !== 'axes' ||
      !spec.plot.groups.some(
        (g) => g.kind === 'line' && g.stack === 'none' && g.series.some((s) => s.number === number),
      ))
  )
    return refuse('not_that_kind', 'Only an unstacked line can override missing values')
  if (
    stockKindOf(spec) !== undefined &&
    [change.colour, change.width, change.dash, change.smooth === false ? undefined : change.smooth].some(
      (one) => one !== undefined,
    )
  )
    return refuse(
      'not_that_kind',
      'The series of a stock chart have no line of their own. Use setChartStyle with "colours" for the rising and falling rows or for the mark at the close',
    )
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
    const isUnpainted = change.colour === 'none',
      colour = change.colour === undefined || isUnpainted ? undefined : asColourElement(change.colour),
      coloured =
        colour === undefined
          ? isUnpainted
            ? unpainted(s.look, drawn === 'dots' ? 'line' : drawn)
            : s.look
          : drawn === 'dots'
            ? child(child(s.look, 'a:ln'), 'a:noFill') === undefined
              ? paintedWith(s.look, colour, 'line')
              : s.look
            : paintedWith(s.look, colour, drawn)
    const joins =
        drawn === 'dots' && (change.width !== undefined || change.dash !== undefined || change.smooth === true),
      drawnLine =
        joins && child(child(coloured, 'a:ln'), 'a:noFill') !== undefined
          ? paintedWith(coloured, colour ?? asColourElement(seriesColour(s.number)), 'line')
          : coloured
    if (change.fade && (rule.stroked || drawn === 'dots'))
      wrong = refuse('invalid', 'Only something with an area can fade, such as a column, a bar, an area or a slice')
    const faded =
      change.fade === undefined ? drawnLine : fadedWith(drawnLine, change.fade, asColourElement(seriesColour(s.number)))
    const lined =
        change.width === undefined && change.dash === undefined
          ? faded
          : withLine(faded, { width: change.width, dash: change.dash }),
      shown = colour === undefined ? s.marker : markerPainted(s.marker, colour),
      old = child(shown, 'c:symbol')?.attributes['val']
    const marker = !symbols
      ? shown
      : change.markers === 'none'
        ? noMarker()
        : shown === undefined || old === 'none'
          ? markerOf(
              change.markers ?? 'circle',
              change.markerSize ?? 7,
              isUnpainted ? seriesColour(s.number) : (change.colour ?? seriesColour(s.number)),
            )
          : sizedMarker(shown, change)
    const keys = 'keys' in s ? s.keys : spec.plot.kind === 'axes' ? spec.plot.rows.keys : []
    const labels =
      change.labels === undefined
        ? s.labels
        : withoutEmptyWords(labelsWith(s.labels, change.labels, drawn, size), change.labels?.cells, keys)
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
