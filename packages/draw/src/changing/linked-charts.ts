import { rankedCategories } from '../charts/pareto.ts'
import { Amount, UserText, isRefusal, refuse, type Context, type Refusal } from '@office/core'
import { matched, withData } from '../charts/change-data.ts'
import type { ChartSpec, Data, Name, Value } from '../charts/chart-spec.ts'
import { givenLines } from '../charts/derived.ts'
import type { CellBlock, HasCharts } from '../charts/has-charts.ts'
import type { NewData, NewDots, NewSeries } from '../charts/new-data.ts'
import { formatsOf, type Formats } from '../charts/formats-of-values.ts'
import { cellText, onlyNumbers, tableFrom } from '../charts/table-from-cells.ts'
import type { Link } from '../model/margin.ts'
import { Gathering, pointIds } from './chart-source.ts'
import { chartAt, chartStep, dataOf, linksOf, type ChartReason, type ChartStep } from './chart-step.ts'
import { calledOther, isAnother, newestOf, sourceOfLink } from './following.ts'
import { fieldRoles } from './links-after.ts'

const ownRoles = (count: number): readonly number[] =>
  count === 3
    ? [fieldRoles.low, fieldRoles.middle, fieldRoles.high]
    : count === 2
      ? [fieldRoles.low, fieldRoles.high]
      : [0]
interface Held {
  readonly data: NewData
  readonly numbers: readonly number[]
}
const bare = (values: Data): NewSeries => ({
  values: { values: values.values, format: values.format, formats: values.formats },
})
export function heldData(spec: ChartSpec): Held {
  const { plot, finance } = spec
  if (plot.kind === 'dots')
    return {
      numbers: plot.series.map((s) => s.number),
      data: {
        kind: 'dots',
        series: plot.series.map((s): NewDots => ({
          number: s.number,
          name: s.name,
          x: s.x,
          y: s.y,
          size: s.size,
          texts: s.labels?.cells,
        })),
      },
    }
  const own =
      finance?.kind === 'bridge'
        ? [finance.steps]
        : finance?.kind === 'football_field'
          ? [finance.low, ...(finance.middle === undefined ? [] : [finance.middle]), finance.high]
          : undefined,
    lines = spec.pareto === undefined ? givenLines(spec) : givenLines(spec).slice(0, 1)
  return {
    numbers: own === undefined ? lines.map((l) => l.number) : ownRoles(own.length),
    data: {
      kind: 'table',
      labels: plot.rows.labels,
      series:
        own === undefined ? lines.map((l) => ({ ...bare(l.values), number: l.number, name: l.name })) : own.map(bare),
    },
  }
}
export function numbersGiven(spec: ChartSpec, data: NewData): readonly number[] {
  const { finance, plot } = spec
  if (finance?.kind === 'bridge' || finance?.kind === 'football_field') return ownRoles(data.series.length)
  const found = plot.kind === 'dots' ? matched(plot.series, data.series) : matched(givenLines(spec), data.series)
  let next = spec.nextSeries
  return found.map((s) => s?.number ?? next++)
}
export const feeding = (links: readonly Link[], numbers: readonly number[], labels = true): readonly Link[] =>
  links.flatMap((link) => {
    const { feeds } = link
    if (feeds === undefined) return [link]
    if (!labels && (feeds.part === 'labels' || feeds.part === 'outer')) return []
    return [
      {
        ...link,
        feeds: {
          ...feeds,
          part: feeds.part === 'table' && !labels ? ('columns' as const) : feeds.part,
          series: feeds.series.map((i) => Amount.parse(numbers[i] ?? -1)),
        },
      },
    ]
  })

const inLine = (
  block: CellBlock,
  ownFormat: string | undefined,
): { readonly values: readonly Value[]; readonly texts: readonly (string | null)[]; readonly look: Formats } => {
  const values = block.values.flat(),
    codes = block.formats.flat()
  return {
    values,
    texts: values.map((v, i) => cellText(v, ownFormat ?? codes[i])),
    look: ownFormat === undefined ? formatsOf(values, codes) : { format: ownFormat, formats: undefined },
  }
}
const otherShape = (link: Link): Refusal<ChartReason> =>
  refuse(
    'different_lengths',
    `${link.address} does not have the same columns as when the chart was made. Use setChartData to say what the chart shows now`,
  )
function read(
  held: Held,
  link: Link,
  block: CellBlock,
): { readonly held: Held; readonly link: Link } | Refusal<ChartReason> {
  const { data, numbers } = held,
    { feeds } = link
  if (feeds === undefined) return { held, link }
  const place = (i: number): number => feeds.series.findIndex((n) => n === numbers[i]),
    renamed = (name: Name | undefined, said: string | undefined, before: string | undefined): Name | undefined =>
      said !== undefined && said !== '' && before !== undefined && name?.text === before ? { text: said } : name
  const named = (said: readonly (string | undefined)[]): Link => ({
    ...link,
    feeds: { ...feeds, names: said.map((s) => UserText.parse(s ?? '')) },
  })
  if (feeds.part === 'table' || feeds.part === 'columns') {
    const table = tableFrom(block, feeds.across === true ? 'rows' : 'columns').data
    if (table.kind !== 'table' || table.series.length !== feeds.series.length) return otherShape(link)
    if (data.kind === 'dots') {
      const { labels } = table,
        across =
          feeds.part === 'table'
            ? { values: labels.levels[0] ?? [], format: labels.format, formats: labels.formats }
            : undefined
      if (across !== undefined && labels.kind !== 'numbers') return otherShape(link)
      const series = data.series.map((s, i): NewDots => {
        const at = place(i),
          next = table.series[at]
        return next === undefined
          ? s
          : { ...s, name: renamed(s.name, next.name?.text, feeds.names?.[at]), x: across ?? s.x, y: next.values }
      })
      return { held: { numbers, data: { ...data, series } }, link: named(table.series.map((s) => s.name?.text)) }
    }
    const series = data.series.map((s, i): NewSeries => {
      const at = place(i),
        next = table.series[at]
      return next === undefined
        ? s
        : { number: s.number, name: renamed(s.name, next.name?.text, feeds.names?.[at]), values: next.values }
    })
    return {
      held: {
        numbers,
        data: {
          ...data,
          series,
          labels: feeds.part === 'table' && table.labels.kind !== 'none' ? table.labels : data.labels,
        },
      },
      link: named(table.series.map((s) => s.name?.text)),
    }
  }
  const { values, texts, look } = inLine(block, link.ownFormat),
    put = (before: Data | undefined): Data => ({ ...before, ...look, values: onlyNumbers(values) })
  if (feeds.part === 'ids') {
    if (block.values.length > 1 && block.values.some((row) => row.length > 1)) return otherShape(link)
    const ids = pointIds(values)
    return isRefusal(ids) ? ids : { held, link: named(ids) }
  }
  if (feeds.part === 'name') {
    const again = <S extends NewSeries | NewDots>(s: S, i: number): S =>
      place(i) < 0 ? s : { ...s, name: renamed(s.name, texts[0] ?? undefined, feeds.names?.[0]) }
    return {
      link: named([texts[0] ?? undefined]),
      held: {
        numbers,
        data:
          data.kind === 'dots'
            ? { ...data, series: data.series.map(again) }
            : { ...data, series: data.series.map(again) },
      },
    }
  }
  if (data.kind === 'dots')
    return {
      link,
      held: {
        numbers,
        data: {
          ...data,
          series: data.series.map((s, i) =>
            place(i) < 0
              ? s
              : feeds.part === 'x'
                ? { ...s, x: put(s.x) }
                : feeds.part === 'y'
                  ? { ...s, y: put(s.y) }
                  : feeds.part === 'size'
                    ? { ...s, size: put(s.size) }
                    : feeds.part === 'texts'
                      ? { ...s, texts: { texts } }
                      : s,
          ),
        },
      },
    }
  if (feeds.part === 'values')
    return {
      link,
      held: {
        numbers,
        data: { ...data, series: data.series.map((s, i) => (place(i) < 0 ? s : { ...s, values: put(s.values) })) },
      },
    }
  if (feeds.part !== 'labels' && feeds.part !== 'outer') return otherShape(link)
  const { labels } = data,
    level = feeds.part === 'outer' ? (feeds.level ?? 1) : 0,
    numeric =
      labels.levels.length <= 1 &&
      values.some((v) => typeof v === 'number') &&
      values.every((v) => v === null || typeof v === 'number')
  return {
    link,
    held: {
      numbers,
      data: {
        ...data,
        labels: numeric
          ? { ...labels, ...look, kind: 'numbers', levels: [values] }
          : {
              ...labels,
              kind: labels.levels.length > 1 ? 'levels' : 'text',
              levels: labels.levels.map((l, i) => (i === level ? texts : l)),
            },
      },
    },
  }
}

const categoryIds = (link: Link): boolean => link.feeds?.part === 'ids' && link.feeds.series.length === 0
const sameFeed = (a: Link, b: Link): boolean => a.artifact === b.artifact && (a.id === b.id || a.address === b.address)
export function keyedData(
  spec: ChartSpec,
  { data, numbers }: Held,
  before: readonly Link[],
  links: readonly Link[],
): NewData | Refusal<ChartReason> {
  const { plot } = spec
  let next = spec.nextRow
  if (data.kind === 'dots' && plot.kind === 'dots') {
    const series = [...data.series]
    for (const link of links) {
      const feeds = link.feeds
      if (feeds?.part !== 'ids') continue
      const [number] = feeds.series,
        i = numbers.findIndex((n) => n === number)
      const group = series[i],
        old = plot.series.find((s) => s.number === number),
        ids = feeds.names
      if (
        group === undefined ||
        ids?.length !== group.y.values.length ||
        (group.texts !== undefined && group.texts.texts.length !== ids.length)
      )
        return otherShape(link)
      const previous = before.find((l) => l.feeds?.part === 'ids' && l.feeds.series[0] === number && sameFeed(l, link))
      const prior = previous?.feeds?.names
      if (previous !== undefined && (old === undefined || prior?.length !== old.keys.length)) return otherShape(link)
      const byId = new Map(prior?.map((id, j) => [id, old?.keys[j]]))
      series[i] = { ...group, keys: ids.map((id) => byId.get(id) ?? next++) }
    }
    return { ...data, series }
  }
  const link = links.find(categoryIds)
  if (link === undefined) return data
  if (data.kind !== 'table' || plot.kind === 'dots' || spec.pareto !== undefined)
    return refuse('invalid', 'Category IDs require a chart with shared categories in source order')
  const ids = link.feeds?.names
  if (
    ids === undefined ||
    data.labels.levels.some((level) => level.length !== ids.length) ||
    data.series.some((s) => s.values.values.length !== ids.length)
  )
    return otherShape(link)
  const previous = before.find((l) => categoryIds(l) && sameFeed(l, link))
  const prior = previous?.feeds?.names
  if (previous !== undefined && prior?.length !== plot.rows.keys.length) return otherShape(link)
  const byId = new Map(prior?.map((id, i) => [id, plot.rows.keys[i]]))
  return { ...data, keys: ids.map((id) => byId.get(id) ?? next++) }
}
function missingAfter(
  keys: readonly number[],
  moved: readonly number[] | undefined,
): (before: Data | undefined, after: Data | undefined) => boolean {
  const positions = moved === undefined ? undefined : new Map(moved.map((key, i) => [key, i]))
  return (before, after) =>
    before?.values.some((value, i) => {
      const row = positions === undefined ? i : positions.get(keys[i] ?? -1)
      return typeof value === 'number' && row !== undefined && after?.values[row] === null
    }) === true
}
function losesNumber(before: NewData, after: NewData, plot: ChartSpec['plot']): boolean {
  if (before.kind === 'dots' && after.kind === 'dots' && plot.kind === 'dots') {
    return before.series.some((s, i) => {
      const now = after.series[i],
        lost = missingAfter(plot.series[i]?.keys ?? [], now?.keys)
      return lost(s.x, now?.x) || lost(s.y, now?.y) || lost(s.size, now?.size)
    })
  }
  if (before.kind !== 'table' || after.kind !== 'table' || plot.kind === 'dots') return false
  const lost = missingAfter(plot.rows.keys, after.keys)
  return before.series.some((s, i) => lost(s.values, after.series[i]?.values))
}
export const canFollow = (file: HasCharts, at: string): boolean => linksOf(file, at).some((l) => l.feeds !== undefined)
export function updatedChart(
  file: HasCharts,
  at: string,
  context: Context,
  oldIsFine: boolean | undefined,
): ChartStep | Refusal<ChartReason> {
  const found = chartAt(file, at)
  if (isRefusal(found)) return found
  const chart = dataOf(found),
    links: Link[] = []
  const before = heldData(chart.spec)
  let held = before
  const all = linksOf(file, at),
    name = file.charts.seatOf(at)?.name ?? 'the chart'
  for (const link of all) {
    const now = newestOf(context, link)
    if (
      now !== undefined &&
      now !== 'gone' &&
      links.some((l) => l.artifact === link.artifact && l.revision !== now.revision)
    )
      return refuse('invalid', 'The spreadsheet revision changed during refresh. Try again')
    if (now === 'gone')
      return refuse(
        'no_numbers',
        `The cells behind it, ${link.address}, are gone from their file. Use setChartData to say what the chart shows now`,
      )
    if (now !== undefined && isAnother(link, now, all)) {
      if (oldIsFine !== true) return calledOther(name, now)
      context.letStand?.({ place: name, value: '', why: 'other_labels' })
    }
    const to = new Gathering(file.charts, context, { artifact: link.artifact, oldIsFine }, found.at),
      block = to.block(sourceOfLink(link), undefined, undefined, now)
    if (isRefusal(block)) return block
    const next = read(held, link, block),
      [fresh] = to.links
    if (isRefusal(next)) return next
    held = next.held
    if (fresh !== undefined)
      links.push({
        ...next.link,
        address: fresh.address,
        revision: fresh.revision,
        mark: fresh.mark,
        state: 'current',
        ...(fresh.confirmedBy === undefined ? {} : { confirmedBy: fresh.confirmedBy }),
      })
  }
  const keyed = keyedData(chart.spec, held, all, links)
  if (isRefusal(keyed)) return keyed
  if (losesNumber(before.data, keyed, chart.spec.plot))
    return refuse(
      'no_numbers',
      'A cell that gave the chart a number is now empty or holds an error. Repair the source, or use setChartData to say what the chart shows now',
    )
  const data = chart.spec.pareto === undefined ? keyed : rankedCategories(keyed, chart.spec.pareto)
  if (isRefusal(data)) return data
  const next = withData(chart, data, found.house, found.source)
  return isRefusal(next)
    ? next
    : chartStep(
        found,
        next,
        links.map((link) => ({ id: link.id, link })),
        'all_numbers',
      )
}
