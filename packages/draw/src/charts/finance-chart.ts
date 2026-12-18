import { isRefusal, some, type NonEmpty, type Refusal } from '@office/core'
import { element } from '@office/ooxml'
import { withLine, type Colour } from './looks.ts'
import { bridgeValues, fieldValues, totalValues, type BridgePart } from './finance-data.ts'
import type { Data, Finance, Group, Labels, Line, Value } from './chart-spec.ts'
import { filled, noMarker, plainLabels, quiet, seriesColour, seriesKept, unseen, drawnLine } from './defaults.ts'
import { words } from './looks.ts'

export interface Counter { readonly take: () => number; readonly next: () => number }
export const countFrom = (from: number): Counter => { let next = from; return { take: () => next++, next: () => next } }
export interface FinanceParts { readonly groups: NonEmpty<Group>; readonly finance: Finance; readonly hidden: readonly number[] }

const line = (number: number, name: string, values: readonly Value[], format: string | undefined, more: Partial<Line>): Line => ({ number, name: { text: name }, values: { values, format }, smooth: false, points: [], kept: [], ...more })
const column = (number: number, name: string, values: readonly Value[], format: string | undefined, colour: Colour | undefined, labels?: Labels): Line =>
  line(number, name, values, format, { look: colour === undefined ? unseen() : filled(colour), labels, kept: seriesKept('column') })
const restyled = (next: Line, before: readonly Line[]): Line => {
  const old = before.find((l) => l.number === next.number)
  return old === undefined ? next : { ...next, name: old.name ?? next.name, look: old.look, labels: next.labels === undefined ? old.labels : { ...(old.labels ?? next.labels), cells: next.labels.cells }, points: next.marker === undefined ? old.points : next.points }
}

export const bridgeNames: Readonly<Record<BridgePart, string>> = { base: 'Base', total: 'Total', up: 'Increase', down: 'Decrease', upBelow: 'Increase below zero', downBelow: 'Decrease below zero', joinA: 'Connector 1', joinB: 'Connector 2', joinC: 'Connector 3', top: 'Change' }
export interface Before { readonly lines: readonly Line[]; readonly groups: readonly Group[] }
const groupLike = (before: Before, kind: Group['kind'], otherwise: Omit<Group, 'series'>, series: NonEmpty<Line>): Group => { const old = before.groups.find((g) => g.kind === kind); return { ...(old ?? otherwise), stack: otherwise.stack, on: 'first', series } }

export function bridge(steps: Data, totals: readonly number[], keys: readonly number[], size: number, counter: Counter, before: Before, old?: Extract<Finance, { readonly kind: 'bridge' }>): FinanceParts {
  const rows = new Set(totals.map((key) => keys.indexOf(key))), { parts, texts } = bridgeValues(steps, rows), format = steps.format ?? '#,##0'
  const crosses = (part: BridgePart): boolean => parts[part].some((v) => typeof v === 'number' && v !== 0)
  const number = (part: BridgePart, needed = true): number => { const has = old?.parts[part] ?? -1; return has >= 0 ? has : needed ? counter.take() : -1 }
  const numbers = { base: number('base'), total: number('total'), up: number('up'), down: number('down'), upBelow: number('upBelow', crosses('upBelow')), downBelow: number('downBelow', crosses('downBelow')), joinA: number('joinA'), joinB: number('joinB'), joinC: number('joinC'), top: number('top') }
  const colours: Partial<Record<BridgePart, Colour>> = { total: seriesColour(0), up: { fixed: '5B9A68' }, down: { fixed: 'C0504D' }, upBelow: { fixed: '5B9A68' }, downBelow: { fixed: 'C0504D' } }
  const bar = (part: BridgePart): readonly Line[] => (numbers[part] < 0 ? [] : [restyled(column(numbers[part], bridgeNames[part], parts[part], format, colours[part]), before.lines)])
  const join = (part: 'joinA' | 'joinB' | 'joinC'): Line => restyled(line(numbers[part], bridgeNames[part], parts[part], format, { look: drawnLine({ theme: 'tx1', lighter: 0.5 }, 0.75), marker: noMarker() }), before.lines)
  const top = restyled(line(numbers.top, bridgeNames.top, parts.top, format, { look: withLine(undefined, { colour: 'none' }), marker: noMarker(), labels: plainLabels('above', { shows: [], cells: { texts }, words: words({ size, colour: { theme: 'tx1' } }) }) }), before.lines)
  const bars = some([...bar('base'), ...bar('total'), ...bar('up'), ...bar('down'), ...bar('upBelow'), ...bar('downBelow')]) ?? [column(numbers.base, bridgeNames.base, parts.base, format, undefined)]
  return {
    groups: [groupLike(before, 'column', { kind: 'column', stack: 'stacked', on: 'first', gap: 40, overlap: 100, varied: false, kept: [] }, bars), groupLike(before, 'line', { kind: 'line', stack: 'none', on: 'first', varied: false, kept: [element('c:marker', { val: 1 })] }, [join('joinA'), join('joinB'), join('joinC'), top])],
    finance: { kind: 'bridge', steps, totals, parts: numbers }, hidden: bars.map((b) => b.number).concat(numbers.joinA, numbers.joinB, numbers.joinC, numbers.top),
  }
}

export function footballField(low: Data, high: Data, middle: Data | undefined, size: number, counter: Counter, before: Before, old?: Extract<Finance, { readonly kind: 'football_field' }>): FinanceParts | Refusal<'invalid'> {
  const derived = fieldValues(low, high, middle)
  if (isRefusal(derived)) return derived
  const format = high.format ?? low.format ?? '#,##0', number = (part: 'base' | 'lower' | 'upper' | 'tail', needed = true): number => { const has = old?.parts[part] ?? -1; return has >= 0 ? has : needed ? counter.take() : -1 }
  const numbers = { base: number('base'), lower: number('lower'), upper: number('upper', middle !== undefined), tail: number('tail') }, look = words({ size, colour: quiet })
  const edge = withLine(filled(seriesColour(0)), { colour: { theme: 'bg1' }, width: 1.5 })
  const bars: NonEmpty<Line> = [
    restyled(column(numbers.base, 'Low', derived.base, format, undefined, plainLabels('inside_end', { words: look })), before.lines),
    restyled({ ...column(numbers.lower, middle === undefined ? 'Low to high' : 'Low to middle', derived.lower, format, seriesColour(0)), look: middle === undefined ? filled(seriesColour(0)) : edge }, before.lines),
    ...(numbers.upper < 0 ? [] : [restyled({ ...column(numbers.upper, 'Middle to high', derived.upper, format, seriesColour(0)), look: edge }, before.lines)]),
    restyled(column(numbers.tail, 'High', derived.tail, format, undefined, plainLabels('inside_base', { shows: [], cells: { texts: derived.texts }, words: look })), before.lines),
  ]
  return { groups: [groupLike(before, 'bar', { kind: 'bar', stack: 'stacked', on: 'first', gap: 60, overlap: 100, varied: false, kept: [] }, bars)], finance: { kind: 'football_field', low, high, middle, parts: numbers }, hidden: bars.map((b) => b.number) }
}

export function totalLine(lines: readonly Line[], count: number, number: number, size: number, before: readonly Line[]): Line {
  return restyled(line(number, 'Total', totalValues(lines.map((l) => l.values), count), lines[0]?.values.format, { look: withLine(undefined, { colour: 'none' }), marker: noMarker(), labels: plainLabels('above', { words: words({ size, bold: true, colour: { theme: 'tx1' } }) }) }), before)
}
