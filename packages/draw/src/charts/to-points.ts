import { each, refuse, some, type NonEmpty, type Refusal } from '@office/core'
import { element } from '@office/ooxml'
import { drawnAs, linesOf, type Chart, type Wrong } from './chart.ts'
import type { Drawn } from './chart-rules.data.ts'
import type { Axes, ChartSpec, Data, Dots, Line, Plot, Source } from './chart-spec.ts'
import { asColourElement, asItWas, dotMarker, fillColour, lostPieces, mainColour, styledFor } from './convert-series.ts'
import { dotAxes, plainLabels, seriesColour, withFormat } from './defaults.ts'
import { readsPosition, settled } from './derived.ts'
import { newLine } from './new-series.ts'
import { matched } from './change-data.ts'
import { isNumber } from './new-data.ts'
import { wouldLose, type KindChange } from './kind-options.ts'
export function asDots(spec: ChartSpec, change: KindChange, source: Source): Chart | Refusal<Wrong> {
  const { plot } = spec,
    sized = change.kind === 'bubble',
    given = change.dots,
    drawn: Drawn = sized ? 'bubble' : 'dots'
  if (plot.kind !== 'dots' && spec.finance !== undefined && spec.finance.kind !== 'growth')
    return refuse('not_that_kind', 'A finance chart cannot become a scatter chart. Make a new one')
  const held = readsPosition(spec)
  if (held !== undefined) return refuse('unknown_content', `This chart has ${held}. Remove them first`)
  const old =
      plot.kind === 'dots'
        ? plot.series
        : linesOf(spec).filter((l) => spec.finance?.kind !== 'growth' || l.number !== spec.finance.arrow),
    wasDrawn = (number: number): Drawn =>
      plot.kind === 'dots'
        ? plot.sized
          ? 'bubble'
          : 'dots'
        : plot.kind === 'axes'
          ? drawnAs(plot.groups.find((g) => g.series.some((s) => s.number === number)) ?? plot.groups[0])
          : plot.kind === 'blocks'
            ? plot.drawn
            : plot.kind
  const lost = wouldLose(
    old.flatMap((s) => lostPieces(s, drawn)),
    change.mayLose,
  )
  if (lost !== undefined) return lost
  const dressed = (said: Line | Dots, x: Data, y: Data, size: Data | undefined, keys: readonly number[]): Dots => {
    const { s, drawn: from } = asItWas<Line | Dots>(said, wasDrawn(said.number)),
      { number, name, look, marker, smooth, points, labels, kept } = s,
      styled = styledFor({ number, name, look, marker, smooth, points, labels, kept }, from, drawn),
      colour = mainColour(look, marker, from) ?? fillColour(look) ?? asColourElement(seriesColour(number))
    const { values: _values, ownLabels: _own, ...plain } = { values: undefined, ownLabels: undefined, ...styled }
    return {
      ...plain,
      marker: sized ? undefined : marker !== undefined && plot.kind === 'dots' ? marker : dotMarker(colour),
      keys,
      x: withFormat(x),
      y: withFormat(y),
      size: size === undefined ? undefined : withFormat(size),
    }
  }
  if (given !== undefined) {
    const pairs = matched<Line | Dots>(old, given),
      used: Dots[] = []
    let next = spec.nextSeries
    for (const [i, d] of given.entries()) {
      if (
        d.x.values.length !== d.y.values.length ||
        (d.size !== undefined && d.size.values.length !== d.y.values.length)
      )
        return refuse('different_lengths', 'Each point needs its own x and y')
      if (!d.y.values.some(isNumber)) return refuse('no_numbers', 'A series has no numbers')
      if (sized !== (d.size !== undefined))
        return refuse(
          'needs_data',
          sized ? 'A bubble chart needs a size for each point' : 'A scatter chart has no sizes',
        )
      const pair = pairs[i],
        blank: Line = newLine({ name: d.name, values: d.y }, pair?.number ?? next, 'column')
      if (pair === undefined) next++
      const made = dressed(
        pair ?? blank,
        d.x,
        d.y,
        d.size,
        d.y.values.map((_, n) => n),
      )
      used.push({
        ...made,
        name: d.name ?? made.name,
        points: [],
        labels:
          d.texts === undefined
            ? made.labels === undefined
              ? undefined
              : { ...made.labels, points: [], cells: undefined }
            : { ...(made.labels ?? plainLabels('right', { shows: [] })), points: [], cells: d.texts },
      })
    }
    const series = some(used)
    return series === undefined
      ? refuse('no_numbers', 'A chart needs at least one series')
      : dotChart({ ...spec, source, nextSeries: next }, series, sized, plot)
  }
  if (sized && !(plot.kind === 'dots' && plot.sized))
    return refuse(
      'needs_data',
      'A bubble chart needs x, y and a size for each point of each series. Give them as "data"',
    )
  if (plot.kind === 'dots') {
    const series = each(plot.series, (s) => dressed(s, s.x, s.y, sized ? s.size : undefined, s.keys))
    return dotChart({ ...spec, source }, series, sized, plot)
  }
  const xs = plot.rows.labels.kind === 'numbers' ? plot.rows.labels : undefined,
    level = xs?.levels[0],
    series = some(
      linesOf(spec).map((s) =>
        dressed(
          s,
          { values: level ?? [], format: xs?.format, formats: xs?.formats, from: xs?.from },
          s.values,
          undefined,
          plot.rows.keys,
        ),
      ),
    )
  if (level === undefined || !level.some(isNumber) || series === undefined)
    return refuse('needs_data', 'A scatter chart needs x and y for each series. Give them as "data"')
  return dotChart(spec, series, false, plot)
}
function dotChart(spec: ChartSpec, series: NonEmpty<Dots>, sized: boolean, plot: Plot): Chart | Refusal<Wrong> {
  const axes = plot.kind === 'dots' ? plot.first : dotAxes(series[0].x.format, series[0].y.format),
    titled: Axes = plot.kind === 'axes' ? { x: axes.x, y: { ...axes.y, title: plot.first.y.title } } : axes
  return settled({
    ...spec,
    finance: undefined,
    straights: [],
    plot: {
      kind: 'dots',
      sized,
      style: 'lineMarker',
      series,
      first: titled,
      varied: false,
      scale: sized ? ((plot.kind === 'dots' ? plot.scale : undefined) ?? 60) : undefined,
      kept: sized ? [element('c:showNegBubbles', { val: 0 })] : [],
    },
  })
}
