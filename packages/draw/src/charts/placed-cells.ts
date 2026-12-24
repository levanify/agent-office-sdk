import { movedErrors } from './series-analysis.ts'
import { each, isRefusal } from '@office/core'
import { movedGroups, withMarks } from './block-marks.ts'
import { ends } from './change-data.ts'
import { financeAgain } from './change-finance.ts'
import { dotsOf, linesOf, makeChart, rowsOf, type Chart } from './chart.ts'
import type { ChartSpec, Data, Dots, Labels, Line, Name, Plot, RowLabels, Title, Value } from './chart-spec.ts'
import { settled } from './derived.ts'
import { emptied } from './emptied-chart.ts'
import { givenTo, ownFinance, type OwnFinance } from './finance-data.ts'
import { withNothingCut, withPlot } from './from-zero.ts'
import type { CellBlock } from './has-charts.ts'
import { withNiceFormat, type House } from './defaults.ts'
import { withFollowedFormats } from './followed-formats.ts'
import { formatsOf, type Formats } from './formats-of-values.ts'
import { cellText, onlyNumbers } from './table-from-cells.ts'
import { largest } from './largest.ts'

export type CellsAt = (from: string) => CellBlock | undefined
export interface FromCells {
  readonly chart: Chart
  readonly broken: string | undefined
}
interface Run {
  readonly values: readonly Value[]
  readonly formats: readonly (string | undefined)[]
  readonly keys: readonly number[] | undefined
  readonly across: boolean
}

class Placed {
  readonly #cells: CellsAt
  constructor(cells: CellsAt) {
    this.#cells = cells
  }
  block(from: string | undefined): CellBlock | undefined {
    return from === undefined || from === '' ? undefined : this.#cells(from)
  }
  run(from: string | undefined, before: readonly number[]): Run | undefined {
    const block = this.block(from),
      height = block?.values.length ?? 0,
      width = block?.values[0]?.length ?? 0
    if (block === undefined || height === 0 || width === 0 || (height > 1 && width > 1)) return undefined
    const across =
      height === 1 &&
      (width > 1 ||
        (block.columnKeys?.[0] !== undefined && block.columnKeys[0] === before[0] && block.rowKeys?.[0] !== before[0]))
    return {
      values: block.values.flat(),
      formats: block.formats.flat(),
      keys: across ? block.columnKeys : block.rowKeys,
      across,
    }
  }
  text(from: string | undefined): string | undefined {
    const block = this.block(from)
    return block === undefined
      ? undefined
      : block.values.flatMap((r, i) => r.map((v, j) => cellText(v, block.formats[i]?.[j]) ?? '')).join(' ')
  }
  name(name: Name | undefined): Name | undefined {
    const text = this.text(name?.from)
    return name === undefined || text === undefined ? name : { ...name, text }
  }
  title(title: Title | undefined): Title | undefined {
    const text = this.text(title?.from)
    return title === undefined || text === undefined ? title : { ...title, text }
  }
}
function formatsIn({ values, formats }: Run, before: string | undefined): Formats {
  const said = formatsOf(values, formats)
  return said.format !== undefined
    ? said
    : { format: values.some((v) => typeof v === 'number') ? 'General' : before, formats: undefined }
}
class Moved {
  readonly keys: readonly number[]
  readonly #next: ReadonlyMap<number, number>
  readonly #before: readonly number[]
  constructor(before: readonly number[], now: readonly number[], opening: boolean) {
    const there = new Set(now),
      byPlace = opening || before.every((key, i) => key === i) || !before.some((key) => there.has(key))
    this.keys = now
    this.#before = before
    this.#next = new Map(
      before.flatMap((key, i): readonly (readonly [number, number])[] => {
        const next = byPlace ? now[i] : key
        return next === undefined || !there.has(next) ? [] : [[key, next]]
      }),
    )
  }
  errors(series: Line | Dots, placed: Placed): Line['kept'] {
    if (!series.kept.some((e) => e.name === 'c:errBars')) return series.kept
    const from = this.spread(this.#before.map((_, i) => i))
    return movedErrors(series.kept, from, (where) => placed.run(where, this.keys)?.values)
  }
  key(key: number): number | undefined {
    return this.#next.get(key)
  }
  held<T extends { readonly key: number }>(points: readonly T[], count = this.keys.length): readonly T[] {
    const there = new Set(this.keys.slice(0, count))
    return points.flatMap((p) => {
      const key = this.key(p.key)
      return key === undefined || !there.has(key) ? [] : [{ ...p, key }]
    })
  }
  data(data: Data, run: Run | undefined, numbers = true): Data {
    const place = new Map(this.keys.map((key, i) => [key, i])),
      values = run === undefined ? this.spread(data.values) : numbers ? onlyNumbers(run.values) : run.values
    if (run !== undefined) return { ...data, values, ...formatsIn(run, data.format) }
    const formats = data.formats?.flatMap(([i, code]): readonly (readonly [number, string])[] => {
      const at = place.get(this.#next.get(this.#before[i] ?? -1) ?? -1)
      return at === undefined || typeof values[at] !== 'number' ? [] : [[at, code]]
    })
    return { ...data, values, formats: formats === undefined || formats.length === 0 ? undefined : formats }
  }
  spread<V extends Value>(values: readonly V[]): readonly (V | null)[] {
    const old = new Map(this.#before.map((key, i) => [this.#next.get(key) ?? -1, values[i] ?? null]))
    return this.keys.map((key) => old.get(key) ?? null)
  }
}

function labelsWith(labels: Labels | undefined, placed: Placed, moved: Moved, count: number): Labels | undefined {
  if (labels === undefined) return undefined
  const run = placed.run(labels.cells?.from, moved.keys)
  return {
    ...labels,
    points: moved.held(labels.points, count),
    cells:
      labels.cells === undefined
        ? undefined
        : run === undefined
          ? { ...labels.cells, texts: moved.spread(labels.cells.texts).slice(0, count) }
          : { ...labels.cells, texts: run.values.map((v, i) => cellText(v, run.formats[i])).slice(0, count) },
  }
}
function liesAcross({ values: cells }: CellBlock, values: Run | undefined, levels: number): boolean {
  const down = cells[0]?.length === levels,
    across = cells.length === levels
  return down === across ? values?.across === true : across
}
const movedLabels = ({ values, format, formats }: Data): Pick<RowLabels, 'levels' | 'format' | 'formats'> => ({
  levels: [values],
  format,
  formats,
})
const withCodes = (before: Formats, said: Formats): Formats =>
  said.format === undefined ? { format: before.format, formats: undefined } : said
function withGroups(labels: RowLabels, placed: Placed, values: Run | undefined): RowLabels {
  const [level, ...more] = labels.levels
  if (labels.kind !== 'text' || level === undefined || more.length > 0 || level.some((v) => v !== null)) return labels
  const cells = placed.block(labels.from)?.values ?? [],
    down = cells.length,
    across = cells[0]?.length ?? 0
  return down > 1 && across > 1
    ? {
        kind: 'levels',
        levels: Array.from({ length: values?.across === true ? down : across }, () => level.map(() => null)),
        from: labels.from,
      }
    : labels
}
function rowLabels(given: RowLabels, placed: Placed, values: Run | undefined, moved: Moved): RowLabels {
  const labels = withGroups(given, placed, values)
  if (labels.kind === 'none') return labels
  if (labels.kind === 'levels') {
    const block = placed.block(labels.from)
    if (block === undefined) return { ...labels, levels: labels.levels.map((level) => moved.spread(level)) }
    const down = !liesAcross(block, values, labels.levels.length),
      depth = down ? (block.values[0]?.length ?? 1) : block.values.length
    const at = (row: number, level: number): string | null =>
      down
        ? cellText(block.values[row]?.[level] ?? null, block.formats[row]?.[level])
        : cellText(block.values[level]?.[row] ?? null, block.formats[level]?.[row])
    return {
      ...labels,
      levels: Array.from({ length: depth }, (_, level) => moved.keys.map((__, row) => at(row, depth - 1 - level))),
    }
  }
  const run = placed.run(labels.from, moved.keys),
    level = labels.levels[0] ?? []
  if (run === undefined)
    return {
      ...labels,
      ...movedLabels(moved.data({ values: level, format: labels.format, formats: labels.formats }, undefined)),
    }
  const numeric = labels.kind === 'numbers' && run.values.every((v) => v === null || typeof v === 'number'),
    shown = run.values.slice(0, moved.keys.length)
  return numeric
    ? { ...labels, ...withCodes(labels, formatsOf(shown, run.formats)), levels: [shown] }
    : { kind: 'text', levels: [shown.map((v, i) => cellText(v, run.formats[i]))], from: labels.from }
}

const longest = (runs: readonly (Run | undefined)[]): readonly number[] | undefined =>
  runs.reduce<readonly number[] | undefined>(
    (most, r) => (r?.keys !== undefined && r.keys.length > (most?.length ?? 0) ? r.keys : most),
    undefined,
  )
function sameRows(
  runs: readonly (Run | undefined)[],
  before: readonly number[],
  opening: boolean,
): readonly number[] | undefined {
  const long = longest(runs),
    others = runs.flatMap((r) =>
      r?.keys === undefined ||
      (r.keys.length === long?.length && r.keys[0] === long[0] && r.keys.at(-1) === long.at(-1))
        ? []
        : [r.keys],
    )
  if (long === undefined || opening || others.length === 0 || before.every((key, i) => key === i)) return long
  const there = new Set(before),
    kept = (keys: readonly number[]): number => keys.reduce((sum, key) => sum + (there.has(key) ? 1 : 0), 0)
  return rowKeys(
    others.reduce((best, keys) => (kept(keys) > kept(best) ? keys : best), long),
    long,
  )
}
function labelKeys(
  given: RowLabels,
  placed: Placed,
  before: readonly number[],
  values: Run | undefined,
): readonly number[] | undefined {
  const labels = withGroups(given, placed, values)
  if (labels.kind === 'none') return undefined
  if (labels.kind !== 'levels') return placed.run(labels.from, before)?.keys
  const block = placed.block(labels.from)
  return block === undefined
    ? undefined
    : liesAcross(block, values, labels.levels.length)
      ? block.columnKeys
      : block.rowKeys
}
function rowKeys(
  values: readonly number[] | undefined,
  labels: readonly number[] | undefined,
): readonly number[] | undefined {
  if (values === undefined || labels === undefined || labels.length <= values.length) return values ?? labels
  const used = new Set(values),
    top = largest(labels, largest(values)) + 1
  return [...values, ...labels.slice(values.length).map((key, i) => (used.has(key) ? top + i : key))]
}
function dotsWith(s: Dots, placed: Placed, opening: boolean): Dots {
  const x = placed.run(s.x.from, s.keys),
    y = placed.run(s.y.from, s.keys),
    size = placed.run(s.size?.from, s.keys),
    texts = placed.run(s.labels?.cells?.from, s.keys),
    moved = new Moved(s.keys, rowKeys(sameRows([y, x], s.keys, opening), longest([size, texts])) ?? s.keys, opening)
  const count = y?.values.length ?? moved.keys.length
  return {
    ...s,
    keys: moved.keys,
    name: placed.name(s.name),
    x: moved.data(s.x, x),
    y: moved.data(s.y, y),
    size: s.size === undefined ? undefined : moved.data(s.size, size),
    kept: moved.errors(s, placed),
    points: moved.held(s.points, count),
    labels: labelsWith(s.labels, placed, moved, count),
  }
}
function titled(spec: ChartSpec, placed: Placed): ChartSpec {
  const { plot } = spec,
    axes = <
      A extends {
        readonly x: { readonly title?: Title | undefined }
        readonly y: { readonly title?: Title | undefined }
      },
    >(
      a: A,
    ): A => ({ ...a, x: { ...a.x, title: placed.title(a.x.title) }, y: { ...a.y, title: placed.title(a.y.title) } })
  const next: Plot =
    plot.kind === 'axes'
      ? { ...plot, first: axes(plot.first), second: plot.second === undefined ? undefined : axes(plot.second) }
      : plot.kind === 'dots'
        ? { ...plot, first: axes(plot.first) }
        : plot
  return { ...spec, title: placed.title(spec.title), plot: next }
}

export function withCells(chart: Chart, cells: CellsAt, house: House, opening = false): FromCells {
  const placed = new Placed(cells),
    spec = titled(chart.spec, placed),
    rows = rowsOf(spec),
    { finance } = spec
  const done = (next: Chart | { readonly message: string }): FromCells => {
    if (!('message' in next)) {
      const followed = withFollowedFormats(chart.spec, next.spec),
        again = followed === next.spec ? next : makeChart(followed)
      const whole = withPlot(isRefusal(again) ? next : again, (plot) => withNothingCut(plot, chart.spec.plot))
      return { chart: isRefusal(whole) ? next : whole, broken: undefined }
    }
    const bare = settled(emptied(spec))
    return { chart: isRefusal(bare) ? chart : bare, broken: next.message }
  }
  if (rows === undefined)
    return spec.plot.kind === 'dots'
      ? done(
          settled({
            ...spec,
            plot: { ...spec.plot, series: each(spec.plot.series, (s) => dotsWith(s, placed, opening)) },
            nextRow: dotsOf(spec).some((s) => placed.run(s.y.from, s.keys)?.keys === undefined) ? spec.nextRow : 0,
          }),
        )
      : { chart, broken: undefined }
  const owner = ownFinance(finance),
    own = givenTo(finance)?.map(({ data }) => data)
  const sources = own ?? linesOf(spec).map((l) => l.values),
    runs = sources.map((d) => placed.run(d.from, rows.keys)),
    placing = runs.find((r) => r !== undefined),
    long = sameRows(runs, rows.keys, opening),
    found =
      own !== undefined && long !== undefined
        ? long
        : rowKeys(long, labelKeys(rows.labels, placed, rows.keys, placing)),
    moved = new Moved(rows.keys, found ?? rows.keys, opening),
    labels = rowLabels(rows.labels, placed, placing, moved)
  const line = (s: Line): Line => {
    const run = own === undefined ? placed.run(s.values.from, rows.keys) : undefined,
      count = run?.values.length ?? moved.keys.length
    return {
      ...s,
      name: placed.name(s.name),
      values: own === undefined ? moved.data(s.values, run) : s.values,
      kept: moved.errors(s, placed),
      points: moved.held(s.points, count),
      groups: movedGroups(s.groups, (keys) => keys.flatMap((key) => moved.key(key) ?? [])),
      labels: labelsWith(s.labels, placed, moved, count),
    }
  }
  const now = { keys: moved.keys, labels },
    { plot } = spec,
    next: ChartSpec = { ...spec, nextRow: found === undefined ? spec.nextRow : 0 }
  const financed = (after: OwnFinance, drawn: Plot): FromCells =>
    done(
      financeAgain(
        { ...next, finance: after, plot: drawn },
        after,
        {
          kind: 'table',
          labels,
          series: (own ?? []).map((d, i) => ({ values: withNiceFormat(moved.data(d, runs[i])) })),
          keys: moved.keys,
          nextRow: next.nextRow,
        },
        house,
        spec.source,
      ),
    )
  const keptRows = { ...rows, keys: rows.keys.map((k) => moved.key(k) ?? -1 - k) }
  switch (plot.kind) {
    case 'dots':
      return { chart, broken: undefined }
    case 'pie':
      return done(
        settled({ ...next, plot: { ...plot, rows: now, shown: line(plot.shown), notShown: plot.notShown.map(line) } }),
      )
    case 'blocks': {
      const named = placed.block(rows.labels.from) !== undefined
      const series = each(plot.series, (s) => {
        const next = line(s)
        return named && next.waiting !== undefined
          ? withMarks(next, next.waiting, { drawn: plot.drawn, rows: now })
          : next
      })
      return done(settled({ ...next, plot: { ...plot, rows: now, series } }))
    }
    case 'rings': {
      const series = each(plot.series, line)
      return owner === undefined
        ? done(settled({ ...next, plot: { ...plot, rows: now, series } }))
        : financed(owner, { ...plot, rows: keptRows, series })
    }
    case 'axes': {
      const groups = each(plot.groups, (g) => ({ ...g, series: each(g.series, line) }))
      if (owner !== undefined)
        return financed(
          owner.kind === 'bridge' ? { ...owner, totals: owner.totals.flatMap((k) => moved.key(k) ?? []) } : owner,
          { ...plot, rows: keptRows, groups },
        )
      const growth =
        finance?.kind === 'growth'
          ? ends(
              { ...finance, fromRow: moved.key(finance.fromRow) ?? -1, toRow: moved.key(finance.toRow) ?? -1 },
              { ...rows, keys: rows.keys.map((k) => moved.key(k) ?? -1) },
              now,
            )
          : finance
      return done(settled({ ...next, finance: growth, plot: { ...plot, rows: now, groups } }))
    }
  }
}
