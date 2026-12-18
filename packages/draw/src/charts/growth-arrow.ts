import { power } from '@office/core'
import { child, element, elementsOf, withChildren, type Element } from '@office/ooxml'
import { formatNumber } from '../locale/number-format.ts'
import { linesOf } from './chart.ts'
import type { ChartSpec, Data, Line, Plot, Value } from './chart-spec.ts'
import { drawnLine, noMarker, plainLabels, quiet } from './defaults.ts'
import { words } from './looks.ts'

export const arrowName = 'Growth arrow'
export const growthFormat = '"CAGR "+0.0%;"CAGR "-0.0%;"CAGR "0.0%'
export const liftShare = 0.1

type Growth = Extract<ChartSpec['finance'], { readonly kind: 'growth' }>
export interface GrowthEnds { readonly from: number; readonly to: number; readonly start: number; readonly end: number; readonly rate: number }
export function growthFrom({ plot }: Pick<ChartSpec, 'plot'>, finance: Growth): GrowthEnds | undefined {
  const line = linesOf({ plot }).find((l) => l.number === finance.series), keys = plot.kind === 'axes' ? plot.rows.keys : [], from = keys.indexOf(finance.fromRow), to = keys.indexOf(finance.toRow), start = line?.values.values[from], end = line?.values.values[to]
  if (from === to || typeof start !== 'number' || typeof end !== 'number' || start <= 0 || end <= 0) return undefined
  return { from, to, start, end, rate: power(end / start, 1 / (finance.periods ?? Math.max(1, Math.abs(to - from)))) - 1 }
}
export const middleOf = (from: number, to: number): number => Math.floor((from + to) / 2)
export interface ArrowValues { readonly values: readonly Value[]; readonly texts: readonly (string | null)[] }
export function arrowValues(ends: GrowthEnds | undefined, given: readonly Data[], count: number): ArrowValues {
  if (ends === undefined) return { values: Array.from({ length: count }, () => null), texts: Array.from({ length: count }, () => null) }
  const { from, to, start, end, rate } = ends, numbers = given.flatMap((d) => d.values.filter((v) => typeof v === 'number')), first = Math.min(from, to), last = Math.max(from, to), middle = middleOf(from, to)
  const lift = liftShare * (numbers.reduce((a, b) => Math.max(a, b), 0) - numbers.reduce((a, b) => Math.min(a, b), 0))
  return {
    values: Array.from({ length: count }, (_, i) => (i < first || i > last ? null : start + (i - from) / (to - from) * (end - start) + lift)),
    texts: Array.from({ length: count }, (_, i) => (i === middle ? formatNumber(rate, growthFormat).text : null)),
  }
}
export const newArrow = (number: number, size: number): Line => ({
  number, name: { text: arrowName }, values: { values: [] }, look: drawnLine(quiet, 1), marker: noMarker(), smooth: false, points: [], kept: [], labels: plainLabels('above', { shows: [], cells: { texts: [] }, words: words({ size, bold: true, colour: { theme: 'dark1' } }) }),
})
const withHead = (look: Element | undefined, end: 'a:headEnd' | 'a:tailEnd'): Element => {
  const line = child(look, 'a:ln') ?? element('a:ln'), pointed = withChildren(line, [...elementsOf(line).filter((e) => e.name !== 'a:headEnd' && e.name !== 'a:tailEnd'), element(end, { type: 'triangle' })])
  return element('c:spPr', {}, [...(look === undefined ? [] : elementsOf(look).filter((e) => e.name !== 'a:ln')), pointed])
}
export function arrowAgain(old: Line, plot: Extract<Plot, { readonly kind: 'axes' }>, finance: Growth, given: readonly Line[]): Line {
  const { keys } = plot.rows, ends = growthFrom({ plot }, finance), { values, texts } = arrowValues(ends, given.map((l) => l.values), keys.length), forward = ends === undefined || ends.to > ends.from, tip = ends === undefined ? undefined : keys[forward ? ends.to : ends.to + 1]
  const format = given.find((l) => l.number === finance.series)?.values.format
  return {
    ...old, values: { values, format }, labels: old.labels === undefined ? undefined : { ...old.labels, cells: { texts } },
    points: tip === undefined ? [] : [{ key: tip, parts: [noMarker(), withHead(old.look, forward ? 'a:tailEnd' : 'a:headEnd')] }],
  }
}
