import { quadrants } from './slice-pin.ts'
import { attribute, child, element, elementsOf, type Element } from '@office/ooxml'
import { errorTexts, uris } from './chart-rules.data.ts'
import {
  groupKinds,
  isStock,
  lineBlanks,
  type LineBlanks,
  type ChartSpec,
  type Data,
  type Finance,
  type LookBefore,
  type SlicePin,
  type Straight,
} from './chart-spec.ts'
import { largest } from './largest.ts'
import { numberData } from './write-data.ts'

const listText = (keys: readonly number[]): string => {
  const parts: string[] = []
  for (let i = 0; i < keys.length;) {
    let j = i
    while (j + 1 < keys.length && keys[j + 1] === (keys[j] ?? 0) + 1) j++
    parts.push(j > i ? `${keys[i] ?? 0}-${keys[j] ?? 0}` : String(keys[i] ?? 0))
    i = j + 1
  }
  return parts.join(' ')
}
export function readList(text: string | undefined, most: number): readonly number[] {
  const found: number[] = []
  for (const part of (text ?? '').split(' ')) {
    const [from = NaN, to = from] = part === '' ? [] : part.split('-').map(Number)
    if (Number.isInteger(from) && Number.isInteger(to))
      for (let n = from; n <= to && found.length < most; n++) found.push(n)
  }
  return found
}
function keysFor(text: string | undefined, count: number): readonly number[] {
  const kept = readList(text, count),
    top = largest(kept.map((k) => k + 1))
  return new Set(kept).size < kept.length
    ? Array.from({ length: count }, (_, i) => i)
    : [...kept, ...Array.from({ length: count - kept.length }, (_, i) => top + i)]
}
const plain = (keys: readonly number[]): boolean => keys.every((k, i) => k === i)
const named = (parts: Readonly<Record<string, number>>): string =>
  Object.entries(parts)
    .sort(([a], [b]) => (a < b ? -1 : 1))
    .map(([name, n]) => `${name}=${n}`)
    .join(' ')
const numbers = (name: string, data: Data | undefined): Element | undefined =>
  data === undefined ? undefined : numberData(`ao:${name}`, data, data.from)

function financeElement(f: Finance): Element {
  switch (f.kind) {
    case 'bridge':
      return element('ao:finance', { kind: f.kind, totals: listText(f.totals), parts: named(f.parts) }, [
        numbers('steps', f.steps),
      ])
    case 'football_field':
      return element('ao:finance', { kind: f.kind, parts: named(f.parts) }, [
        numbers('low', f.low),
        numbers('high', f.high),
        numbers('middle', f.middle),
      ])
    case 'gauge':
      return element('ao:finance', { kind: f.kind, parts: named(f.parts) }, [numbers('dial', f.dial)])
    case 'stacked_totals':
      return element('ao:finance', { kind: f.kind, parts: named({ total: f.total }) })
    case 'growth':
      return element('ao:finance', {
        kind: f.kind,
        parts: named({
          arrow: f.arrow,
          series: f.series,
          from: f.fromRow,
          to: f.toRow,
          ...(f.periods === undefined ? {} : { periods: f.periods }),
        }),
      })
  }
}
export function memoryElement(spec: ChartSpec): Element | undefined {
  const keyed =
    spec.plot.kind === 'dots'
      ? spec.plot.series
          .filter((s) => !plain(s.keys))
          .map((s) => element('ao:points', { series: s.number, keys: listText(s.keys) }))
      : plain(spec.plot.rows.keys)
        ? []
        : [element('ao:points', { keys: listText(spec.plot.rows.keys) })]
  const usualSeries = usualNext(spec).series,
    usualRow = usualNext(spec).row
  const counts =
    spec.nextSeries === usualSeries && spec.nextRow === usualRow
      ? []
      : [element('ao:next', { series: spec.nextSeries, row: spec.nextRow })]
  const straights = spec.straights.map((s) => element('ao:straight', { series: s.series, averageOf: s.averageOf }))
  const { plot } = spec,
    looks = (
      plot.kind === 'pie'
        ? [plot.shown, ...plot.notShown]
        : plot.kind === 'rings' || plot.kind === 'blocks'
          ? plot.series
          : plot.kind === 'axes'
            ? plot.groups.flatMap((g) => (isStock(g.kind) ? g.series : []))
            : []
    ).flatMap(({ number, before }) =>
      before === undefined
        ? []
        : [
            element('ao:look', { series: number, kind: before.drawn, smooth: before.smooth }, [
              before.look,
              before.marker,
            ]),
          ],
    )
  const pareto = spec.pareto === undefined ? [] : [element('ao:pareto', { threshold: spec.pareto.threshold })]
  const pin = plot.kind === 'pie' || plot.kind === 'rings' ? plot.pin : undefined
  const closed = plot.kind === 'rings' && plot.hole === 0 ? [element('ao:closedCentre')] : []
  const policies =
    plot.kind === 'axes'
      ? plot.groups.flatMap((g) =>
          g.series.flatMap((s) =>
            s.lineBlanks === undefined ? [] : [element('ao:lineBlanks', { series: s.number, val: s.lineBlanks })],
          ),
        )
      : []
  const errors =
    plot.kind === 'blocks'
      ? plot.series[0].values.values.flatMap((v, at) =>
          typeof v === 'string' && errorTexts.has(v) ? [element('ao:error', { at, is: v })] : [],
        )
      : []
  const alignment = spec.alignClusterLabels === true ? [element('ao:alignClusterLabels')] : []
  const all = [
    ...alignment,
    ...policies,
    ...errors,
    ...closed,
    ...(pin === undefined ? [] : [element('ao:slicePin', { ...pin })]),
    ...pareto,
    ...counts,
    ...keyed,
    ...looks,
    ...straights,
    ...(spec.finance === undefined ? [] : [financeElement(spec.finance)]),
  ]
  return all.length === 0 ? undefined : element('c:ext', { uri: uris.ours }, [element('ao:memory', {}, all)])
}
export function usualNext(spec: Pick<ChartSpec, 'plot'>): { readonly series: number; readonly row: number } {
  const { plot } = spec
  const numbersHere =
    plot.kind === 'axes'
      ? plot.groups.flatMap((g) => g.series.map((s) => s.number))
      : plot.kind === 'pie'
        ? [plot.shown, ...plot.notShown].map((s) => s.number)
        : plot.series.map((s) => s.number)
  const highest = (keys: readonly number[]): number => keys.reduce((most, k) => Math.max(most, k + 1), 0)
  return {
    series: highest(numbersHere),
    row:
      plot.kind === 'dots'
        ? plot.series.reduce((most, s) => Math.max(most, highest(s.keys)), 0)
        : highest(plot.rows.keys),
  }
}

export interface Memory {
  readonly lineBlanks: ReadonlyMap<number, LineBlanks>
  readonly alignClusterLabels: boolean
  readonly closedCentre: boolean
  readonly errors: ReadonlyMap<number, string>
  readonly pin: SlicePin | undefined
  readonly pareto: ChartSpec['pareto']
  readonly next: { readonly series: number; readonly row: number } | undefined
  readonly rows: (count: number) => readonly number[]
  readonly points: (series: number, count: number) => readonly number[]
  readonly looks: ReadonlyMap<number, LookBefore>
  readonly straights: readonly Straight[]
  readonly finance:
    ((data: (parent: Element | undefined) => Data | undefined, count: number) => Finance | undefined) | undefined
}
export function readMemory(ext: Element | undefined): Memory {
  const held = child(ext, 'ao:memory'),
    all = held === undefined ? [] : elementsOf(held),
    next = child(held, 'ao:next'),
    series = Number(attribute(next, 'series')),
    row = Number(attribute(next, 'row'))
  const pin = child(held, 'ao:slicePin'),
    ring = Number(attribute(pin, 'series')),
    key = Number(attribute(pin, 'key')),
    endAt = quadrants.find((q) => String(q) === attribute(pin, 'endAt'))
  const ranked = child(held, 'ao:pareto'),
    threshold = Number(ranked?.attributes['threshold'])
  const pointed = all.filter((e) => e.name === 'ao:points'),
    kept = child(held, 'ao:finance')
  return {
    lineBlanks: new Map(
      all.flatMap((e): readonly (readonly [number, LineBlanks])[] => {
        if (e.name !== 'ao:lineBlanks') return []
        const policy = lineBlanks.find((p) => p === attribute(e, 'val')),
          number = Number(attribute(e, 'series'))
        return policy !== undefined && Number.isSafeInteger(number) && number >= 0 ? [[number, policy]] : []
      }),
    ),
    alignClusterLabels: child(held, 'ao:alignClusterLabels') !== undefined,
    closedCentre: child(held, 'ao:closedCentre') !== undefined,
    errors: new Map(
      all.flatMap((e): readonly (readonly [number, string])[] => {
        const said = e.name === 'ao:error' ? attribute(e, 'is') : undefined
        return said !== undefined && errorTexts.has(said) ? [[Number(attribute(e, 'at')), said]] : []
      }),
    ),
    pin:
      endAt !== undefined && Number.isSafeInteger(ring) && ring >= 0 && Number.isSafeInteger(key) && key >= 0
        ? { series: ring, key, endAt }
        : undefined,
    pareto: ranked === undefined ? undefined : threshold > 0 && threshold <= 1 ? { threshold } : {},
    next: next !== undefined && Number.isInteger(series) && Number.isInteger(row) ? { series, row } : undefined,
    rows: (count) => keysFor(pointed.find((e) => e.attributes['series'] === undefined)?.attributes['keys'], count),
    points: (number, count) =>
      keysFor(pointed.find((e) => Number(e.attributes['series'] ?? -1) === number)?.attributes['keys'], count),
    looks: new Map(
      all.flatMap((e): readonly (readonly [number, LookBefore])[] => {
        const drawn = e.name === 'ao:look' ? groupKinds.find((k) => k === e.attributes['kind']) : undefined
        return drawn === undefined
          ? []
          : [
              [
                Number(e.attributes['series']),
                {
                  drawn,
                  look: child(e, 'c:spPr'),
                  marker: child(e, 'c:marker'),
                  smooth: e.attributes['smooth'] === '1',
                },
              ],
            ]
      }),
    ),
    straights: all
      .filter((e) => e.name === 'ao:straight')
      .map((e) => ({
        series: Number(e.attributes['series']),
        averageOf: e.attributes['averageOf'] === undefined ? undefined : Number(e.attributes['averageOf']),
      })),
    finance: kept === undefined ? undefined : (data, count) => readFinance(kept, data, count),
  }
}
function readFinance(
  e: Element,
  data: (parent: Element | undefined) => Data | undefined,
  count: number,
): Finance | undefined {
  const parts = new Map(
    (e.attributes['parts'] ?? '').split(' ').map((p): readonly [string, number] => {
      const [name = '', n] = p.split('=')
      return [name, Number(n)]
    }),
  )
  const part = (name: string): number => parts.get(name) ?? -1
  switch (e.attributes['kind']) {
    case 'bridge': {
      const steps = data(child(e, 'ao:steps'))
      return steps === undefined
        ? undefined
        : {
            kind: 'bridge',
            steps,
            totals: readList(e.attributes['totals'], count),
            parts: {
              base: part('base'),
              up: part('up'),
              down: part('down'),
              total: part('total'),
              upBelow: part('upBelow'),
              downBelow: part('downBelow'),
              joinA: part('joinA'),
              joinB: part('joinB'),
              joinC: part('joinC'),
              top: part('top'),
            },
          }
    }
    case 'football_field': {
      const low = data(child(e, 'ao:low')),
        high = data(child(e, 'ao:high')),
        middle = data(child(e, 'ao:middle'))
      return low === undefined || high === undefined
        ? undefined
        : {
            kind: 'football_field',
            low,
            high,
            middle,
            parts: { base: part('base'), lower: part('lower'), upper: part('upper'), tail: part('tail') },
          }
    }
    case 'gauge': {
      const dial = data(child(e, 'ao:dial'))
      return dial === undefined
        ? undefined
        : {
            kind: 'gauge',
            dial,
            parts: { text: part('text'), limits: part('limits'), bands: part('bands'), value: part('value') },
          }
    }
    case 'stacked_totals':
      return { kind: 'stacked_totals', total: part('total') }
    case 'growth':
      return {
        kind: 'growth',
        arrow: part('arrow'),
        series: part('series'),
        fromRow: part('from'),
        toRow: part('to'),
        periods: parts.get('periods'),
      }
    case undefined:
    default:
      return undefined
  }
}
