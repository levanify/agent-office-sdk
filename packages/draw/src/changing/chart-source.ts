import { Result, Schema } from 'effect'
import {
  taking,
  readAs,
  type Context,
  isRefusal,
  type LinkedRange,
  type LinkedValue,
  type OldNumber,
  PersonId,
  type Refusal,
  refuse,
  UserText,
} from '@office/core'
import type { Wrong } from '../charts/chart.ts'
import type { Data, RowLabels, StockKind, Value } from '../charts/chart-spec.ts'
import type { CellBlock, ChartReader } from '../charts/has-charts.ts'
import { withoutNumbers, type Cells, type NewData, type NewDots, type NewSeries } from '../charts/new-data.ts'
import { formatsOf } from '../charts/formats-of-values.ts'
import { stockDirection } from '../charts/stock.ts'
import { cellText, onlyNumbers, tableFrom } from '../charts/table-from-cells.ts'
import { Link, LinkFeeds, LinkId } from '../model/margin.ts'

export const Values = Schema.Union([
  Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(2_000)).annotate({
    description: 'Range, e.g. Revenue!B2:F2',
  }),
  Schema.Array(Schema.Union([Schema.Finite, Schema.String.check(Schema.isMaxLength(2_000)), Schema.Null])).check(
    Schema.isMaxLength(100_000),
  ),
]).annotate({ description: 'null leaves a gap' })
const Format = Schema.optional(
  Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(255)).annotate({
    description: 'For typed numbers, e.g. 0.0%',
  }),
)
const SeriesSource = taking({
  name: Schema.optional(
    Schema.String.check(Schema.isMaxLength(2_000)).annotate({ description: 'Name or cell, e.g. =Revenue!B1' }),
  ),
  values: Values,
  format: Format,
})
const PointsSource = taking({
  name: Schema.optional(Schema.String.check(Schema.isMaxLength(2_000))),
  ids: Schema.optional(
    Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(2_000)).annotate({
      description: 'Unique point ID range',
    }),
  ),
  x: Values,
  y: Values,
  size: Schema.optional(Values),
  texts: Schema.optional(Values),
  format: Format,
})
export const ChartSource = taking({
  range: Schema.optional(
    Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(2_000)).annotate({
      description: 'Labels and numbers, e.g. Revenue!A1:F6. Headers name series.',
    }),
  ),
  seriesIn: Schema.optional(Schema.Literals(['columns', 'rows'])),
  labels: Schema.optional(Values),
  outerLabels: Schema.optional(
    Schema.Array(Values)
      .check(Schema.isMinLength(1), Schema.isMaxLength(7))
      .annotate({ description: 'Outer first. null repeats the last label' }),
  ),
  series: Schema.optional(Schema.Array(SeriesSource).check(Schema.isMinLength(1), Schema.isMaxLength(255))),
  points: Schema.optional(
    Schema.Array(PointsSource)
      .check(Schema.isMinLength(1), Schema.isMaxLength(255))
      .annotate({ description: 'Scatter or bubble' }),
  ),
  sourceRevision: Schema.optional(Schema.Natural.annotate({ description: 'Require previewed workbook revision' })),
  artifact: Schema.optional(
    Schema.String.check(Schema.isMaxLength(200)).annotate({ description: 'Workbook ID of linked ranges' }),
  ),
  labelFormat: Format,
  oldIsFine: Schema.optional(
    Schema.Boolean.annotate({ description: 'Only with human approval of stale or possibly stale data.' }),
  ),
}).annotate({ description: 'Use range, labels with series, or points' })
export const WholeChartSource = taking({
  ...ChartSource.fields,
  ids: Schema.optional(
    Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(2_000)).annotate({
      description: 'Unique category IDs, so styles track rows',
    }),
  ),
}).annotate({ description: 'Use range, labels with series, or points' })
export type ChartSource = typeof WholeChartSource.Type
export interface Gathered {
  readonly data: NewData
  readonly links: readonly Link[]
  readonly missing: number
  readonly ignored: number
}

const said = (v: LinkedValue): Value => (v.kind === 'number' ? v.number : v.kind === 'text' ? v.text : null)
const linkedBlock = (range: LinkedRange): CellBlock => ({
  values: range.rows.map((r) => r.map(said)),
  formats: range.formats ?? range.rows.map((r) => r.map(() => range.format)),
  rowKeys: undefined,
  columnKeys: undefined,
  old: range.old ? 1 : 0,
  missing: range.rows.reduce((sum, r) => sum + r.filter((v) => v.kind === 'missing').length, 0),
  from: () => undefined,
})
interface Given extends Data {
  readonly cells?: Cells
  readonly texts: readonly (string | null)[]
  readonly keys?: readonly number[] | undefined
}
interface Fed {
  readonly part: LinkFeeds['part']
  readonly series?: number
  readonly level?: number
}
const fedBy = ({ part, series, level }: Fed): LinkFeeds =>
  Schema.decodeUnknownSync(LinkFeeds)({
    part,
    series: series === undefined ? [] : [series],
    ...(level === undefined ? {} : { level }),
  })
const withName = (feeds: LinkFeeds, { rows, format }: LinkedRange): LinkFeeds => {
  const value = rows[0]?.[0]
  return feeds.part === 'name' && value !== undefined
    ? { ...feeds, names: [Schema.decodeUnknownSync(UserText)(cellText(said(value), format) ?? '')] }
    : feeds
}
const mostShown = 12
export function pointIds(values: readonly Value[]): readonly UserText[] | Refusal<'invalid'> {
  const ids: UserText[] = []
  for (const value of values) {
    if (value === null || String(value).trim() === '') return refuse('invalid', 'Every point needs a non-empty ID')
    ids.push(Schema.decodeUnknownSync(UserText)(String(value)))
  }
  return new Set(ids).size === ids.length ? ids : refuse('invalid', 'Each point ID must be unique within a group')
}
export class Gathering {
  readonly #charts: ChartReader
  readonly #context: Context
  readonly #source: Pick<ChartSource, 'artifact' | 'oldIsFine' | 'sourceRevision'>
  readonly #at: UserText
  readonly #links: Link[] = []
  #missing = 0
  constructor(
    charts: ChartReader,
    context: Context,
    source: Pick<ChartSource, 'artifact' | 'oldIsFine' | 'sourceRevision'>,
    at: UserText,
  ) {
    this.#charts = charts
    this.#context = context
    this.#source = source
    this.#at = at
  }
  get links(): readonly Link[] {
    return this.#links
  }
  get missing(): number {
    return this.#missing
  }
  block(
    address: string,
    feeds?: LinkFeeds,
    ownFormat?: string,
    found?: LinkedRange,
  ): CellBlock | Refusal<Wrong | 'unconfirmed'> {
    const { artifact } = this.#source,
      linked = found ?? (artifact === undefined ? undefined : this.#context.linked(artifact, address))
    if (linked === 'gone' || (artifact !== undefined && linked === undefined))
      return refuse('invalid', `"${address}" cannot be read in that file. It is not there, or you cannot open it`)
    const expected = this.#source.sourceRevision ?? this.#links[0]?.revision
    if (linked !== undefined && expected !== undefined && linked.revision !== expected)
      return refuse('invalid', 'The spreadsheet revision changed. Preview the ranges again')
    const block = linked === undefined ? this.#charts.cells(address, this.#context) : linkedBlock(linked)
    if (block === undefined)
      return refuse(
        'invalid',
        `"${address}" is a range of cells, and this file has none. Give the ID of the spreadsheet as "artifact", or give the numbers themselves`,
      )
    if (isRefusal(block)) return block
    const old: OldNumber = {
      place: address,
      value: block.values
        .flat()
        .slice(0, mostShown)
        .map((v) => String(v ?? ''))
        .join(', '),
      ...(artifact === undefined ? {} : { artifact }),
    }
    if (block.old > 0 && this.#source.oldIsFine !== true)
      return refuse(
        'unconfirmed',
        `A number in "${address}" is out of date or may be old. A person has to confirm that it still holds`,
        undefined,
        [old],
      )
    if (block.old > 0) this.#context.letStand?.(old)
    this.#missing += block.missing
    if (linked !== undefined) {
      const ids = feeds?.part === 'ids' ? pointIds(block.values.flat()) : undefined
      if (isRefusal(ids)) return ids
      this.#links.push(
        this.#link(linked, ids === undefined || feeds === undefined ? feeds : { ...feeds, names: ids }, ownFormat),
      )
    }
    return block
  }
  values(given: typeof Values.Type, format?: string, feeds?: Fed): Given | Refusal<Wrong | 'unconfirmed'> {
    if (typeof given !== 'string') return { values: given, format, texts: given.map((v) => cellText(v, format)) }
    const block = this.block(given, feeds === undefined ? undefined : fedBy(feeds), format)
    if (isRefusal(block)) return block
    const height = block.values.length,
      width = block.values[0]?.length ?? 0
    if (height > 1 && width > 1)
      return refuse(
        'invalid',
        `"${given}" has ${height} rows and ${width} columns. Values come from one row or one column`,
      )
    if (format !== undefined && this.#source.artifact === undefined)
      return refuse(
        'invalid',
        `"${given}" brings its own number format, and the chart follows it. Leave "format" out here and set the number format of the cells`,
      )
    const codes = block.formats.flat(),
      values = block.values.flat()
    return {
      values,
      cells: { address: given, waits: block.values.some((r, i) => r.some((_, j) => block.waits?.(i, j) === true)) },
      ...(format === undefined ? formatsOf(values, codes) : { format }),
      from: block.from(0, 0, height - 1, width - 1),
      texts: values.map((v, i) => cellText(v, format ?? codes[i])),
      keys: height === 1 && width > 1 ? block.columnKeys : block.rowKeys,
    }
  }
  #link(range: LinkedRange, feeds: LinkFeeds | undefined, ownFormat: string | undefined): Link {
    const by = readAs(PersonId, this.#context.author)
    return Schema.decodeUnknownSync(Link)({
      id: Schema.decodeUnknownSync(LinkId)(`l_${this.#context.ids.next().replace(/[^0-9A-Za-z]/g, '')}`),
      at: this.#at,
      kind: 'embeds',
      artifact: range.artifact,
      address: Schema.decodeUnknownSync(UserText)(range.at ?? range.address),
      revision: range.revision,
      mark: range.mark,
      value: null,
      shown: '',
      ...(range.format === undefined ? {} : { format: range.format }),
      ...(ownFormat === undefined ? {} : { ownFormat }),
      ...(feeds === undefined ? {} : { feeds: withName(feeds, range) }),
      ...(range.old && Result.isSuccess(by) ? { confirmedBy: by.success } : {}),
      state: 'current',
    })
  }
}
type Stopped = Refusal<Wrong | 'unconfirmed'>
export function nameFrom(to: Gathering, name: string | undefined, series?: number): NewSeries['name'] | Stopped {
  if (name === undefined || !name.startsWith('=')) return name === undefined ? undefined : { text: name }
  const cell = to.values(name.slice(1), undefined, series === undefined ? undefined : { part: 'name', series })
  return isRefusal(cell) ? cell : { text: cell.texts[0] ?? '', from: cell.from }
}

function labelsFrom(to: Gathering, source: ChartSource): RowLabels | Stopped {
  if (source.labels === undefined)
    return source.outerLabels === undefined
      ? { kind: 'none', levels: [] }
      : refuse('invalid', 'Outer labels stand above "labels", so give those as well')
  const inner = to.values(source.labels, source.labelFormat, { part: 'labels' })
  if (isRefusal(inner)) return inner
  if (source.outerLabels !== undefined) {
    const levels: (readonly Value[])[] = []
    for (const [i, given] of source.outerLabels.entries()) {
      const level = to.values(given, undefined, { part: 'outer', level: source.outerLabels.length - i })
      if (isRefusal(level)) return level
      levels.push(level.texts)
    }
    return { kind: 'levels', levels: [inner.texts, ...levels.toReversed()] }
  }
  const numbers =
    inner.values.some((v) => typeof v === 'number') && inner.values.every((v) => v === null || typeof v === 'number')
  return numbers
    ? { kind: 'numbers', levels: [inner.values], from: inner.from, format: inner.format, formats: inner.formats }
    : { kind: 'text', levels: [inner.texts], from: inner.from }
}
const texts = (values: readonly Value[]): number => values.filter((v) => typeof v === 'string' && v !== '').length
export function gather(
  charts: ChartReader,
  context: Context,
  source: ChartSource,
  at: UserText,
  stock?: StockKind,
): Gathered | Stopped {
  const to = new Gathering(charts, context, source, at),
    ways = [source.range, source.series, source.points].filter((x) => x !== undefined).length
  let ignored = 0
  const numbers = ({ values, from, format, formats }: Data): Data => {
    ignored += texts(values) - texts(onlyNumbers(values))
    return { values: onlyNumbers(values), from, format, formats }
  }
  const done = (data: NewData): Gathered => ({ data, links: to.links, missing: to.missing, ignored })
  if (source.sourceRevision !== undefined && source.artifact === undefined)
    return refuse('invalid', 'A source revision requires a linked spreadsheet')
  if (ways !== 1) return refuse('invalid', 'Give one of these: "range", or "labels" with "series", or "points"')
  if (
    source.ids !== undefined &&
    (source.artifact === undefined ||
      source.series === undefined ||
      typeof source.labels !== 'string' ||
      source.outerLabels?.some((level) => typeof level !== 'string') ||
      source.series.some((s) => typeof s.values !== 'string'))
  )
    return refuse('invalid', 'Category IDs need linked ranges for the labels and every series')
  if (source.range !== undefined) {
    const block = to.block(source.range)
    if (isRefusal(block)) return block
    const way = source.seriesIn ?? (stock === undefined ? undefined : stockDirection(stock, block)),
      read = tableFrom(block, way, source.range)
    ignored = read.textsIgnored
    if (read.data.series.length === 0) return withoutNumbers([{ cells: { address: source.range, waits: false } }])
    const { series } = read.data,
      feeds = Schema.decodeUnknownSync(LinkFeeds)({
        part: 'table',
        across: read.across,
        series: series.map((_, i) => i),
        names: series.map((s) => s.name?.text ?? ''),
      })
    return {
      ...done(
        read.rowKeys === undefined || read.data.kind !== 'table' ? read.data : { ...read.data, keys: read.rowKeys },
      ),
      links: to.links.map((l) => ({ ...l, feeds })),
    }
  }
  if (source.points !== undefined) {
    const series: NewDots[] = []
    for (const [i, p] of source.points.entries()) {
      const fed = (part: LinkFeeds['part']): Fed => ({ part, series: i }),
        name = nameFrom(to, p.name, i),
        x = to.values(p.x, undefined, fed('x')),
        y = to.values(p.y, p.format, fed('y')),
        size = p.size === undefined ? undefined : to.values(p.size, undefined, fed('size')),
        label = p.texts === undefined ? undefined : to.values(p.texts, undefined, fed('texts'))
      for (const part of [name, x, y, size, label]) if (isRefusal(part)) return part
      if (isRefusal(name) || isRefusal(x) || isRefusal(y) || isRefusal(size) || isRefusal(label))
        return refuse('invalid', 'Those points cannot be read')
      if (p.ids !== undefined) {
        if (
          source.artifact === undefined ||
          [p.x, p.y, p.size, p.texts].some((v) => v !== undefined && typeof v !== 'string')
        )
          return refuse('invalid', 'Point IDs need linked ranges for every role')
        const ids = to.values(p.ids, undefined, fed('ids'))
        if (isRefusal(ids)) return ids
        if (ids.values.length !== y.values.length || (label !== undefined && label.values.length !== ids.values.length))
          return refuse('different_lengths', 'Give one ID and, when linked, one label per point')
      }
      series.push({
        name,
        cells: y.cells,
        keys: y.keys ?? x.keys,
        x: numbers(x),
        y: numbers(y),
        size: size === undefined ? undefined : numbers(size),
        texts: label === undefined ? undefined : { texts: label.texts, from: label.from },
      })
    }
    return done({ kind: 'dots', series })
  }
  const labels = labelsFrom(to, source),
    series: NewSeries[] = []
  let keys: readonly number[] | undefined
  if (isRefusal(labels)) return labels
  for (const [i, s] of (source.series ?? []).entries()) {
    const name = nameFrom(to, s.name, i),
      values = to.values(s.values, s.format, { part: 'values', series: i })
    if (isRefusal(name)) return name
    if (isRefusal(values)) return values
    if (values.keys !== undefined && values.keys.length > (keys?.length ?? 0)) keys = values.keys
    series.push({ name, cells: values.cells, values: numbers(values) })
  }
  if (source.ids !== undefined) {
    const ids = to.values(source.ids, undefined, { part: 'ids' })
    if (isRefusal(ids)) return ids
    if (
      labels.levels.some((level) => level.length !== ids.values.length) ||
      series.some((s) => s.values.values.length !== ids.values.length)
    )
      return refuse('different_lengths', 'Give one ID, label and value per category')
  }
  return done({
    kind: 'table',
    labels,
    series,
    keys: series.every((s) => s.values.values.length === keys?.length) ? keys : undefined,
  })
}
