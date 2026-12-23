import { onlyNumbers } from './table-from-cells.ts'
import { aligned } from './slice-pin.ts'
import { each, some, type NonEmpty, type Refusal } from '@office/core'
import { attribute, child, type Element } from '@office/ooxml'
import { linesOf, makeChart, rowsOf, seriesOf, type Chart, type Wrong } from './chart.ts'
import type { Axes, ChartSpec, Data, Dots, Group, Labels, Line, Plot, Rows, Value } from './chart-spec.ts'
import { stackedLines, straightHolds, straightValue, totalValues } from './finance-data.ts'
import { arrowAgain } from './growth-arrow.ts'
import { uris } from './chart-rules.data.ts'
import { labelTextsOf, movedFormats, type Formats } from './formats-of-values.ts'
import { putExtension } from './extensions.ts'
import { usualNext } from './memory.ts'
import { cellsReadIn, readsCells } from './read-data.ts'

const inUse = (labels: Labels | undefined, keys: ReadonlySet<number>): Labels | undefined =>
  labels === undefined || labels.points.every((p) => keys.has(p.key))
    ? labels
    : { ...labels, points: labels.points.filter((p) => keys.has(p.key)) }
const fitted = <S extends Line | Dots>(s: S, keys: ReadonlySet<number>): S => ({
  ...s,
  points: s.points.every((p) => keys.has(p.key)) ? s.points : s.points.filter((p) => keys.has(p.key)),
  labels: inUse(s.labels, keys),
})
const withTextLabels = (rows: Rows, from1904: boolean): Rows =>
  rows.labels.kind !== 'numbers'
    ? rows
    : {
        ...rows,
        labels: {
          kind: 'text',
          levels: [rows.keys.map((_, i) => labelTextsOf(rows.labels, i, from1904))],
          from: rows.labels.from,
        },
      }
const plainNumbers = (data: Data): Data => ({
  ...data,
  formats: undefined,
  values: onlyNumbers(data.values),
})
function cleanPlot(plot: Plot, from1904: boolean): Plot {
  switch (plot.kind) {
    case 'dots':
      return { ...plot, series: each(plot.series, (s) => fitted(s, new Set(s.keys))) }
    case 'pie': {
      const keys = new Set(plot.rows.keys)
      return { ...plot, shown: fitted(plot.shown, keys), notShown: plot.notShown.map((s) => fitted(s, keys)) }
    }
    case 'rings': {
      const keys = new Set(plot.rows.keys)
      return { ...plot, series: each(plot.series, (s) => fitted(s, keys)) }
    }
    case 'blocks': {
      const keys = new Set(plot.rows.keys)
      return {
        ...plot,
        rows: withTextLabels(plot.rows, from1904),
        series: each(plot.series, (s) => ({ ...fitted(s, keys), values: plainNumbers(s.values) })),
      }
    }
    case 'axes': {
      const keys = new Set(plot.rows.keys),
        groups = each(plot.groups, (g) => ({ ...g, series: each(g.series, (s) => fitted(s, keys)) })),
        second = groups.some((g) => g.on === 'second')
      return { ...plot, groups, second: second ? plot.second : undefined }
    }
  }
}
const recomputed = (
  lines: NonEmpty<Group>,
  number: number,
  values: readonly Value[],
  look: Formats | undefined,
): NonEmpty<Group> =>
  each(lines, (g) => ({
    ...g,
    series: each(g.series, (s) =>
      s.number === number
        ? {
            ...s,
            values: {
              ...s.values,
              values,
              format: look?.format ?? s.values.format,
              formats: look?.formats,
              from: undefined,
            },
          }
        : s,
    ),
  }))

export function settled(spec: ChartSpec): Chart | Refusal<Wrong> {
  const numbers = new Set(seriesOf(spec).map((s) => s.number)),
    straights = spec.straights
      .filter((s) => numbers.has(s.series))
      .map((s) => (s.averageOf === undefined || numbers.has(s.averageOf) ? s : { series: s.series }))
  const finance =
    (spec.finance?.kind === 'stacked_totals' && !numbers.has(spec.finance.total)) ||
    (spec.finance?.kind === 'growth' && !(numbers.has(spec.finance.series) && numbers.has(spec.finance.arrow)))
      ? undefined
      : spec.finance
  let plot = cleanPlot(spec.plot, spec.from1904)
  if (plot.kind === 'pie' || plot.kind === 'rings') plot = aligned(plot)
  if (plot.kind === 'axes') {
    const count = plot.rows.keys.length
    if (finance?.kind === 'stacked_totals')
      plot = {
        ...plot,
        groups: recomputed(
          plot.groups,
          finance.total,
          totalValues(stackedLines({ plot }), count),
          stackedLines({ plot })[0],
        ),
      }
    for (const s of straights) {
      const lines = linesOf({ plot }),
        of = lines.find((l) => l.number === s.averageOf)?.values,
        level =
          s.averageOf === undefined
            ? lines.find((l) => l.number === s.series)?.values.values.find((v) => v !== null)
            : straightValue(of?.values ?? [])
      plot = {
        ...plot,
        groups: recomputed(
          plot.groups,
          s.series,
          Array.from({ length: count }, () => level ?? null),
          { format: of?.format },
        ),
      }
    }
    if (finance?.kind === 'growth') {
      const own = plot,
        given = givenLines({ ...spec, finance, straights, plot })
      plot = {
        ...plot,
        groups: each(plot.groups, (g) => ({
          ...g,
          series: each(g.series, (s) => (s.number === finance.arrow ? arrowAgain(s, own, finance, given) : s)),
        })),
      }
    }
  }
  const next = usualNext({ plot }),
    done = { ...spec, plot }
  return makeChart({
    ...done,
    finance,
    straights: plot.kind === 'axes' ? straights.filter((s) => straightHolds(done, s)) : [],
    nextSeries: Math.max(spec.nextSeries, next.series),
    nextRow: Math.max(spec.nextRow, next.row),
    legend:
      spec.legend === undefined
        ? undefined
        : { ...spec.legend, leftOut: spec.legend.leftOut.filter((n) => numbers.has(n)) },
  })
}
export const derivedNumbers = (spec: ChartSpec): ReadonlySet<number> => {
  const { finance } = spec,
    parts =
      finance === undefined
        ? []
        : finance.kind === 'stacked_totals'
          ? [finance.total]
          : finance.kind === 'growth'
            ? [finance.arrow]
            : Object.values(finance.parts)
  return new Set([...parts, ...spec.straights.map((s) => s.series)].filter((n) => n >= 0))
}
export const givenLines = (spec: ChartSpec): readonly Line[] => {
  const derived = derivedNumbers(spec)
  return linesOf(spec).filter((l) => !derived.has(l.number))
}

export function regrouped(
  groups: readonly { readonly group: Omit<Group, 'series'>; readonly series: readonly Line[] }[],
): NonEmpty<Group> | undefined {
  const filled = some(
    groups.flatMap(({ group, series }) => {
      const lines = some(series)
      return lines === undefined ? [] : [{ ...group, series: lines }]
    }),
  )
  return filled === undefined || filled.some((g) => g.on === 'first')
    ? filled
    : each(filled, (g) => ({ ...g, on: 'first' }))
}
export const axesAfter = (
  plot: Extract<Plot, { readonly kind: 'axes' }>,
  groups: NonEmpty<Group>,
): { readonly first: Axes; readonly second?: Axes | undefined } =>
  plot.groups.some((g) => g.on === 'first') &&
  groups.every((g) => g.on === 'first') &&
  !plot.groups.some(
    (g) => g.on === 'first' && g.series.some((s) => groups.some((n) => n.series.some((x) => x.number === s.number))),
  ) &&
  plot.second !== undefined
    ? {
        first: {
          x: { ...plot.second.x, hidden: plot.first.x.hidden, side: plot.first.x.side },
          y: { ...plot.second.y, side: plot.first.y.side, crosses: plot.first.y.crosses },
        },
      }
    : { first: plot.first, second: plot.second }

const names: ReadonlyMap<string, string> = new Map([
  ['c:errBars', 'error bars that read their sizes from cells'],
  ['c:extLst', 'newer content that reads cells'],
  ['c:dLbls', 'labels that read cells'],
])
const keptParts = (spec: ChartSpec): readonly Element[] => {
  const { plot } = spec
  return [
    ...(plot.kind === 'axes' ? plot.groups.flatMap((g) => g.kept) : plot.kept),
    ...seriesOf(spec).flatMap((s) => [
      ...putExtension(putExtension(s.kept, uris.labelRange, undefined), uris.ours, undefined),
      ...(s.labels?.kept ?? []),
      ...(s.labels?.points ?? []).flatMap((p) => (p.gone === true || p.tint !== undefined ? [] : p.parts)),
    ]),
    ...spec.keptInside,
    ...spec.keptInPlot,
  ]
}
export const cellsReadByKept = (spec: ChartSpec): readonly string[] => cellsReadIn(keptParts(spec))
export function readsPosition(spec: ChartSpec): string | undefined {
  const found = keptParts(spec).find((e) => readsCells([e]))
  return found === undefined ? undefined : (names.get(found.name) ?? `a part called ${found.name}, which reads cells`)
}
export const wordsSize = (words: Element | undefined): number =>
  Number(attribute(child(child(child(words, 'a:p'), 'a:pPr'), 'a:defRPr'), 'sz') ?? 1_000) / 100
export const countOf = (spec: ChartSpec): number => rowsOf(spec)?.keys.length ?? 0
export const movedData = (data: Data, from: readonly number[], to: readonly number[]): Data => {
  const at = new Map(from.map((key, i) => [key, i])),
    cameFrom = to.map((key) => at.get(key)),
    values = cameFrom.map((row) => data.values[row ?? -1] ?? null)
  return { ...data, from: undefined, ...movedFormats(data, values, cameFrom), values }
}
