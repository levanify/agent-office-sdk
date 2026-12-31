import { isRefusal, refuse, type Refusal } from '@office/core'
import { child, childrenOf, element, textOf, withChild, without, type Element } from '@office/ooxml'
import { value, valueOf } from './assembled.ts'
import { fitOf, withFit, withoutFits, type Fit, type FitKind } from './trend-lines.ts'

export interface ErrorRanges {
  readonly plus: string
  readonly minus: string
}
interface Paired {
  readonly ranges?: ErrorRanges
  readonly plus: readonly number[]
  readonly minus: readonly number[]
}
export interface Analysis {
  readonly fit?: Fit | null | undefined
  readonly errors?: Paired | { readonly fixed: number } | { readonly percent: number } | null | undefined
}
const errorAmount = (amount: unknown): boolean => typeof amount === 'number' && Number.isFinite(amount) && amount >= 0
function numbers(sizes: readonly unknown[], count: number, prior?: Element): Element {
  const points =
    sizes.length !== count
      ? []
      : sizes.flatMap((n, idx) => (errorAmount(n) ? [element('c:pt', { idx }, [element('c:v', {}, [String(n)])])] : []))
  return element('c:numCache', prior?.attributes ?? {}, [
    child(prior, 'c:formatCode') ?? element('c:formatCode', {}, ['General']),
    value('c:ptCount', count),
    ...points,
    ...childrenOf(prior, 'c:extLst'),
  ])
}
function amounts(name: string, sizes: readonly number[], from: string | undefined): Element {
  const data = numbers(sizes, sizes.length)
  return element(name, {}, [
    from === undefined ? { ...data, name: 'c:numLit' } : element('c:numRef', {}, [element('c:f', {}, [from]), data]),
  ])
}
export function withAnalysis(
  kept: readonly Element[],
  { fit, errors }: Analysis,
  count: number,
  allowed: boolean,
): readonly Element[] | Refusal<'invalid'> {
  if (fit === undefined && errors === undefined) return kept
  if (!allowed && ((fit !== undefined && fit !== null) || (errors !== undefined && errors !== null)))
    return refuse('invalid', 'Use unstacked lines, columns, bars, areas or a scatter plot')
  const fitted = fit === undefined ? kept : fit === null ? withoutFits(kept) : withFit(kept, fit, count)
  if (isRefusal(fitted)) return fitted
  const next = fitted.filter((e) => errors === undefined || e.name !== 'c:errBars' || valueOf(e, 'c:errDir') === 'x')
  if (errors !== undefined && errors !== null) {
    if ('plus' in errors && (errors.plus.length !== count || errors.minus.length !== count))
      return refuse('invalid', 'Include a plus and minus amount for each point, including blanks')
    const custom = 'plus' in errors,
      kind = custom ? 'cust' : 'fixed' in errors ? 'fixedVal' : 'percentage'
    const parts = custom
      ? [amounts('c:plus', errors.plus, errors.ranges?.plus), amounts('c:minus', errors.minus, errors.ranges?.minus)]
      : [value('c:val', 'fixed' in errors ? errors.fixed : errors.percent)]
    next.push(
      element('c:errBars', {}, [
        value('c:errDir', 'y'),
        value('c:errBarType', 'both'),
        value('c:errValType', kind),
        ...parts,
      ]),
    )
  }
  return next
}
export const directedErrors = (kept: readonly Element[], direction: 'y' | undefined): readonly Element[] =>
  kept.map((e) =>
    e.name !== 'c:errBars' || valueOf(e, 'c:errDir') === 'x'
      ? e
      : direction === undefined
        ? without(e, 'c:errDir')
        : withChild(e, value('c:errDir', direction), ['c:errDir', 'c:errBarType']),
  )

function cached(source: Element | undefined): ReadonlyMap<number, number> {
  const data = child(source, 'c:numLit') ?? child(child(source, 'c:numRef'), 'c:numCache')
  const result = new Map<number, number>()
  for (const point of childrenOf(data, 'c:pt')) {
    const amount = Number(textOf(child(point, 'c:v')))
    if (errorAmount(amount)) result.set(Number(point.attributes['idx']), amount)
  }
  return result
}
export interface Interval {
  readonly low: number
  readonly high: number
}
export interface ErrorBars {
  readonly caps: boolean
  readonly look: Element | undefined
  readonly interval: (index: number, y: number) => Interval | undefined
}
export function errorsOf(e: Element): ErrorBars | undefined {
  const kind = valueOf(e, 'c:errValType'),
    direction = valueOf(e, 'c:errBarType'),
    amount = Number(valueOf(e, 'c:val'))
  if (
    valueOf(e, 'c:errDir') === 'x' ||
    (kind !== 'cust' && ((kind !== 'fixedVal' && kind !== 'percentage') || !Number.isFinite(amount) || amount < 0))
  )
    return undefined
  const plus = cached(child(e, 'c:plus')),
    minus = cached(child(e, 'c:minus'))
  return {
    caps: !['1', 'true'].includes(valueOf(e, 'c:noEndCap') ?? ''),
    look: child(e, 'c:spPr'),
    interval: (index, y) => {
      const size = kind === 'percentage' ? Math.abs(y) * (amount / 100) : amount
      const up = direction === 'minus' ? 0 : kind === 'cust' ? plus.get(index) : size
      const down = direction === 'plus' ? 0 : kind === 'cust' ? minus.get(index) : size
      if (up === undefined || down === undefined) return undefined
      const high = y + up,
        low = y - down
      return Number.isFinite(high) && Number.isFinite(low) && high > low ? { low, high } : undefined
    },
  }
}
export function errorExtent(kept: readonly Element[], values: readonly unknown[]): readonly number[] {
  const points: number[] = []
  for (const e of kept) {
    if (e.name !== 'c:errBars') continue
    const errors = errorsOf(e)
    if (errors === undefined) continue
    for (const [i, y] of values.entries()) {
      const ends = typeof y === 'number' ? errors.interval(i, y) : undefined
      if (ends !== undefined) points.push(ends.low, ends.high)
    }
  }
  return points
}

function errorSettings(e: Element | undefined, count: number): Analysis['errors'] {
  if (e === undefined || valueOf(e, 'c:errBarType') !== 'both') return undefined
  const kind = valueOf(e, 'c:errValType'),
    amount = Number(valueOf(e, 'c:val'))
  if (kind === 'cust') {
    const column = (name: string): readonly number[] => {
      const map = cached(child(e, name))
      return Array.from({ length: count }, (_, i) => map.get(i) ?? Number.NaN)
    }
    const plus = column('c:plus'),
      minus = column('c:minus')
    return plus.every(Number.isFinite) && minus.every(Number.isFinite) ? { plus, minus } : undefined
  }
  if (!Number.isFinite(amount) || amount < 0) return undefined
  return kind === 'fixedVal' ? { fixed: amount } : kind === 'percentage' ? { percent: amount } : undefined
}
export interface Analysed {
  readonly fits: readonly FitKind[]
  readonly errors?: Analysis['errors']
}
export function analysisOf(kept: readonly Element[], count: number): Analysed {
  const errors = errorSettings(
    kept.find((e) => e.name === 'c:errBars' && valueOf(e, 'c:errDir') !== 'x'),
    count,
  )
  return { fits: kept.flatMap((e) => fitOf(e)?.kind ?? []), ...(errors === undefined ? {} : { errors }) }
}

export function errorRanges(kept: readonly Element[], said: (from: string) => string): ErrorRanges | undefined {
  const bars = kept.find(
    (e) =>
      e.name === 'c:errBars' &&
      valueOf(e, 'c:errDir') !== 'x' &&
      valueOf(e, 'c:errBarType') === 'both' &&
      valueOf(e, 'c:errValType') === 'cust',
  )
  const address = (name: string) => textOf(child(child(child(bars, name), 'c:numRef'), 'c:f'))
  const plus = address('c:plus'),
    minus = address('c:minus')
  return plus !== '' && minus !== '' ? { plus: said(plus), minus: said(minus) } : undefined
}

export function movedErrors(
  kept: readonly Element[],
  from: readonly (number | undefined | null)[],
  values?: (where: string) => readonly unknown[] | undefined,
): readonly Element[] {
  return kept.map((e) => {
    if (e.name !== 'c:errBars' || valueOf(e, 'c:errValType') !== 'cust') return e
    return {
      ...e,
      children: e.children.map((side) => {
        if (typeof side === 'string' || (side.name !== 'c:plus' && side.name !== 'c:minus')) return side
        const ref = child(side, 'c:numRef')
        if (ref !== undefined && values !== undefined && valueOf(e, 'c:errDir') !== 'x') {
          const sizes = values(textOf(child(ref, 'c:f')))
          if (sizes === undefined) return side
          const cache = numbers(sizes, from.length, child(ref, 'c:numCache'))
          return withChild(side, withChild(ref, cache, ['c:f', 'c:numCache', 'c:extLst']), ['c:numRef'])
        }
        const data = child(side, 'c:numLit')
        if (data === undefined || (from.length === Number(valueOf(data, 'c:ptCount')) && from.every((v, i) => v === i)))
          return side
        const byIndex = new Map(childrenOf(data, 'c:pt').map((p) => [Number(p.attributes['idx']), p]))
        const points = from.map((index, idx) => {
          const old = byIndex.get(index ?? -1)
          return old === undefined
            ? element('c:pt', { idx }, [element('c:v', {}, ['0'])])
            : { ...old, attributes: { ...old.attributes, idx: String(idx) } }
        })
        const list = [
          ...childrenOf(data, 'c:formatCode'),
          value('c:ptCount', from.length),
          ...points,
          ...childrenOf(data, 'c:extLst'),
        ]
        return { ...side, children: side.children.map((part) => (part === data ? { ...data, children: list } : part)) }
      }),
    }
  })
}
