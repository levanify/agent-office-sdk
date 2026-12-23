import { linesOf, rowsOf, type Chart } from './chart.ts'
import type { ChartSpec, Data, Finance, Line, Value } from './chart-spec.ts'
import { givenLines } from './derived.ts'
import { formatAt } from './formats-of-values.ts'

export interface PlacesOf {
  readonly all: string
  readonly hidden: readonly string[]
  readonly cells: readonly (readonly (string | undefined)[])[]
  readonly formats?: readonly (readonly (string | undefined)[])[]
}
export type PlacesAt = (from: string) => PlacesOf | undefined
export interface SourceRun {
  readonly all: string
  readonly hidden: readonly string[] | 'many'
  readonly cells: readonly (string | undefined)[]
}
export interface Given {
  readonly name: string
  readonly run: SourceRun | undefined
  readonly values: readonly Value[]
  readonly formats: readonly (string | undefined)[]
}
export type PlanKind =
  | { readonly kind: 'bridge'; readonly opening?: boolean; readonly totals: readonly number[] }
  | { readonly kind: 'football_field'; readonly middle: boolean }
  | { readonly kind: 'stacked_totals'; readonly stacked: readonly number[] }
  | {
      readonly kind: 'growth'
      readonly series: number
      readonly from: number
      readonly to: number
      readonly periods: number | undefined
    }
  | { readonly kind: 'averages' }
export interface Average {
  readonly name: string
  readonly of: number | 'total'
}
export interface DataPlan {
  readonly name: string
  readonly count: number
  readonly labels: readonly Given[]
  readonly given: readonly Given[]
  readonly averages: readonly Average[]
  readonly about: PlanKind
}

const formatsFor = ({ format, formats }: Data, count: number): readonly (string | undefined)[] => {
  const own = new Map(formats ?? [])
  return Array.from({ length: count }, (_, i) => own.get(i) ?? format)
}
const mostInOne = 250,
  longest = 3_800
function hiddenIn(places: readonly string[]): SourceRun['hidden'] {
  const groups = Array.from({ length: Math.ceil(places.length / mostInOne) }, (_, i) =>
    places.slice(i * mostInOne, (i + 1) * mostInOne).join(','),
  )
  return groups.reduce((sum, g) => sum + g.length, 0) > longest ? 'many' : groups
}
function runFor(
  from: string | undefined,
  placesAt: PlacesAt,
): { readonly run: SourceRun; readonly across: boolean } | undefined {
  const places = from === undefined || from === '' ? undefined : placesAt(from),
    height = places?.cells.length ?? 0,
    width = places?.cells[0]?.length ?? 0
  return places === undefined || height === 0 || width === 0 || (height > 1 && width > 1)
    ? undefined
    : madeRun(places, height === 1 && width > 1)
}
function madeRun(places: PlacesOf, across: boolean): { readonly run: SourceRun; readonly across: boolean } | undefined {
  const hidden = hiddenIn(places.hidden)
  return across && hidden === 'many'
    ? undefined
    : { across, run: { all: places.all, hidden, cells: places.cells.flat() } }
}
function labelsFor(spec: ChartSpec, placesAt: PlacesAt, across: boolean | undefined): readonly Given[] {
  const rows = rowsOf(spec)
  if (rows === undefined || rows.labels.kind === 'none') return []
  const { labels, keys } = rows,
    places = labels.from === undefined ? undefined : placesAt(labels.from),
    depth = labels.levels.length,
    tall = places?.cells.length === depth,
    wide = places?.cells[0]?.length === depth,
    flat = tall === wide ? across === true : tall
  return labels.levels
    .map((level, i): Given => {
      const place = depth - 1 - i,
        inLevel = <T>(table: readonly (readonly T[])[]): readonly (T | undefined)[] =>
          flat ? (table[place] ?? []) : table.map((row) => row[place]),
        cells = inLevel(places?.cells ?? []),
        codes = inLevel(places?.formats ?? [])
      return {
        name: depth === 1 ? 'Label' : `Label ${place + 1}`,
        values: level,
        formats: keys.map((_, row) =>
          labels.kind === 'numbers'
            ? formatAt(labels, row)
            : labels.kind === 'levels' && codes[row] !== 'General'
              ? codes[row]
              : undefined,
        ),
        run:
          places === undefined ? undefined : { all: places.all, hidden: [], cells: keys.map((_, row) => cells[row]) },
      }
    })
    .toReversed()
}
const aboutOf = (spec: ChartSpec, finance: Finance | undefined, given: readonly Line[]): PlanKind => {
  const keys = rowsOf(spec)?.keys ?? [],
    at = (number: number): number => given.findIndex((l) => l.number === number)
  switch (finance?.kind) {
    case undefined:
      return { kind: 'averages' }
    case 'bridge':
      return {
        kind: 'bridge',
        totals: finance.totals
          .map((k) => keys.indexOf(k))
          .filter((i) => i >= 0)
          .sort((a, b) => a - b),
      }
    case 'football_field':
      return { kind: 'football_field', middle: finance.middle !== undefined }
    case 'stacked_totals': {
      const stacked = new Set(
        spec.plot.kind === 'axes'
          ? spec.plot.groups
              .filter((g) => g.stack === 'stacked' && g.kind !== 'line')
              .flatMap((g) => g.series.map((s) => s.number))
          : [],
      )
      return { kind: 'stacked_totals', stacked: given.flatMap((l, i) => (stacked.has(l.number) ? [i] : [])) }
    }
    case 'growth':
      return {
        kind: 'growth',
        series: at(finance.series),
        from: keys.indexOf(finance.fromRow),
        to: keys.indexOf(finance.toRow),
        periods: finance.periods,
      }
  }
}
export const averagedLines = (spec: ChartSpec): readonly { readonly series: number; readonly averageOf: number }[] =>
  spec.straights.flatMap((s) => (s.averageOf === undefined ? [] : [{ series: s.series, averageOf: s.averageOf }]))

function rootsOf(spec: ChartSpec): (number: number) => number | undefined {
  const next = new Map(averagedLines(spec).map((s) => [s.series, s.averageOf]))
  return (number) => {
    const seen = new Set<number>()
    let at = number
    for (let of = next.get(at); of !== undefined; of = next.get(at)) {
      if (seen.has(at)) return undefined
      seen.add(at)
      at = of
    }
    return at
  }
}
export interface Planned {
  readonly plan: DataPlan
  readonly averaged: readonly number[]
}
export function planOf({ spec }: Chart, name: string, placesAt: PlacesAt): Planned | undefined {
  const { finance } = spec,
    keys = rowsOf(spec)?.keys ?? [],
    lines = givenLines(spec),
    count = keys.length,
    total = finance?.kind === 'stacked_totals' ? finance.total : -1
  const own =
    finance?.kind === 'bridge'
      ? [{ name: 'Step', data: finance.steps }]
      : finance?.kind === 'football_field'
        ? [
            { name: 'Low', data: finance.low },
            ...(finance.middle === undefined ? [] : [{ name: 'Middle', data: finance.middle }]),
            { name: 'High', data: finance.high },
          ]
        : undefined
  const root = rootsOf(spec),
    averaged = averagedLines(spec).flatMap((s) => {
      const of = root(s.averageOf)
      return of === undefined ? [] : [{ series: s.series, averageOf: of }]
    }),
    used = new Set(averaged.map((s) => s.averageOf)),
    plain =
      finance === undefined
        ? lines.filter((l) => used.has(l.number) && runFor(l.values.from, placesAt) !== undefined)
        : lines
  const sources = own ?? plain.map((l, i) => ({ name: l.name?.text ?? `Series ${i + 1}`, data: l.values })),
    runs = sources.map(({ data }) => runFor(data.from, placesAt))
  if (
    count === 0 ||
    runs.every((r) => r === undefined) ||
    sources.some(({ data }, i) => data.from !== undefined && runs[i] === undefined)
  )
    return undefined
  const given = sources.map(({ name: said, data }, i): Given => {
    const run = runs[i]?.run
    return {
      name: said,
      values: Array.from({ length: count }, (_, row) => data.values[row] ?? null),
      formats: formatsFor(data, count),
      run: run === undefined ? undefined : { ...run, cells: Array.from({ length: count }, (_, row) => run.cells[row]) },
    }
  })
  const means = averaged.filter((s) => s.averageOf === total || plain.some((l) => l.number === s.averageOf)),
    averages = means.map((s): Average => ({
      name: linesOf(spec).find((l) => l.number === s.series)?.name?.text ?? 'Average',
      of: s.averageOf === total ? 'total' : plain.findIndex((l) => l.number === s.averageOf),
    }))
  const plan = {
    name,
    count,
    labels: finance === undefined ? [] : labelsFor(spec, placesAt, runs.find((r) => r !== undefined)?.across),
    given,
    averages,
    about: aboutOf(spec, finance, lines),
  }
  return { plan, averaged: means.map((s) => s.series) }
}
export const holdsDerived = ({ spec }: Chart): boolean => spec.finance !== undefined || averagedLines(spec).length > 0
