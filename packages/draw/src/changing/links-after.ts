import { Schema } from 'effect'
import { Amount, refuse, type Refusal } from '@office/core'
import type { ChartSpec } from '../charts/chart-spec.ts'
import { derivedNumbers } from '../charts/derived.ts'
import type { HasCharts } from '../charts/has-charts.ts'
import { seriesOf } from '../charts/chart.ts'
import type { Link, LinkFeeds } from '../model/margin.ts'
import { linksOf, type ChartStep } from './chart-step.ts'

export const fieldRoles = { low: 0, high: 1, middle: 2 } as const
const nobody = -1
const shared: ReadonlySet<LinkFeeds['part']> = new Set(['table', 'labels', 'outer'])
const isEmpty = ({ part, series }: LinkFeeds): boolean => !shared.has(part) && series.every((n) => n === nobody)
type Changed = (feeds: LinkFeeds) => LinkFeeds | undefined
const same = (a: LinkFeeds, b: LinkFeeds | undefined): boolean =>
  b !== undefined &&
  a.part === b.part &&
  a.series.length === b.series.length &&
  a.series.every((n, i) => n === b.series[i])
const changedLinks = (links: readonly Link[], change: Changed): ChartStep['links'] =>
  links.flatMap((link): ChartStep['links'] => {
    const { feeds } = link,
      next = feeds === undefined ? undefined : change(feeds)
    return feeds === undefined || same(feeds, next)
      ? []
      : next === undefined || isEmpty(next)
        ? [{ id: link.id }]
        : [{ id: link.id, link: { ...link, feeds: next } }]
  })
const numbered = (feeds: LinkFeeds, number: (n: number) => number | undefined): LinkFeeds => ({
  ...feeds,
  series: feeds.series.map((n) => Schema.decodeUnknownSync(Amount)(number(n) ?? nobody)),
})

export const linksWithout = (
  file: HasCharts,
  at: string,
  gone: ReadonlySet<number>,
  parts?: ReadonlySet<LinkFeeds['part']>,
): ChartStep['links'] =>
  changedLinks(linksOf(file, at), (feeds) =>
    parts !== undefined && !parts.has(feeds.part) ? feeds : numbered(feeds, (n) => (gone.has(n) ? nobody : n)),
  )

function plainNumbers({ finance }: ChartSpec): (n: number) => number {
  if (finance?.kind === 'bridge') return (n) => (n === 0 ? finance.parts.total : n)
  if (finance?.kind === 'gauge') return (n) => (n === 0 ? finance.parts.value : n)
  if (finance?.kind !== 'football_field') return (n) => n
  const { base, lower, upper } = finance.parts,
    high = finance.middle === undefined ? lower : upper
  return (n) => (n === fieldRoles.low ? base : n === fieldRoles.high ? high : n === fieldRoles.middle ? lower : n)
}
export function linksInKind(
  file: HasCharts,
  at: string,
  before: ChartSpec,
  after: ChartSpec,
  newLabels: boolean,
  mayLose: boolean | undefined,
): ChartStep['links'] | Refusal<'would_lose'> {
  const links = linksOf(file, at),
    from = before.plot.kind === 'dots',
    to = after.plot.kind === 'dots',
    first = seriesOf(before)[0]?.number ?? nobody,
    number = plainNumbers(before),
    there = new Set(seriesOf(after).map((s) => s.number)),
    derived = derivedNumbers(after),
    here = (n: number): number => {
      const next = number(n)
      return there.has(next) && !derived.has(next) ? next : nobody
    }
  if (from !== to && mayLose !== true && links.some((l) => l.feeds?.part === 'texts' || l.feeds?.part === 'ids'))
    return refuse(
      'would_lose',
      'The labels or IDs of the points come from cells of another file, and would no longer follow them. Send "mayLose": true if that is fine',
    )
  const all = [...there].map((n) => Schema.decodeUnknownSync(Amount)(n))
  return changedLinks(links, (said) => {
    const feeds = numbered(said, here),
      { part } = feeds
    if (from === to)
      return (part === 'labels' || part === 'outer') && newLabels
        ? undefined
        : part === 'table' && newLabels
          ? { ...feeds, part: 'columns' }
          : part === 'size' && after.plot.kind === 'dots' && !after.plot.sized
            ? undefined
            : feeds
    if (to)
      return part === 'labels'
        ? { ...feeds, part: 'x', series: all }
        : part === 'values'
          ? { ...feeds, part: 'y' }
          : part === 'outer' || part === 'ids'
            ? undefined
            : feeds
    if (part === 'x')
      return newLabels || !feeds.series.includes(Schema.decodeUnknownSync(Amount)(first))
        ? undefined
        : { ...feeds, part: 'labels', series: [] }
    return part === 'y'
      ? { ...feeds, part: 'values' }
      : part === 'size' || part === 'texts' || part === 'ids'
        ? undefined
        : part === 'table' && newLabels
          ? { ...feeds, part: 'columns' }
          : feeds
  })
}
