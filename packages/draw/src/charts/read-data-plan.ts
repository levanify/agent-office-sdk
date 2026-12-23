import { bridgeParts } from './data-columns.ts'
import { codesIn, kindNames, marker, titles, typedIn, type DataBlock } from './data-cells.ts'
import { blockOf } from './data-formulas.ts'
import type { Average, DataPlan, Given, PlanKind, SourceRun } from './data-plan.ts'
import type { Value } from './chart-spec.ts'
import { letters } from './table-layout.ts'

export interface ShownCell {
  readonly value: Value
  readonly formula: string | undefined
  readonly format: string | undefined
}
export type CellsShown = (row: number, column: number) => ShownCell | undefined
export interface ReadBlock {
  readonly plan: DataPlan
  readonly block: DataBlock
}
const mostSources = 600,
  number = (cell: ShownCell | undefined): number | undefined =>
    typeof cell?.value === 'number' && cell.formula === undefined ? cell.value : undefined
const text = (cell: ShownCell | undefined): string =>
  typeof cell?.value === 'string' ? cell.value : typeof cell?.value === 'number' ? String(cell.value) : ''
const slotRef = /^IF\(ISNUMBER\((.+)\),\1,IF\(ISREF\(\1\)/,
  textRef = /IF\(ISREF\((.+?)\),IF\(\1="",""/

interface Source {
  readonly row: number
  readonly title: string
  readonly name: string
  readonly formula: string | undefined
}
function runOf(
  source: Source,
  slots: string | undefined,
  cells: readonly (string | undefined)[],
): SourceRun | undefined {
  const { formula } = source
  if (formula === undefined) return undefined
  if (source.title === titles.labels) return { all: /^COUNTA\((.+)\)$/.exec(formula)?.[1] ?? '', hidden: [], cells }
  const rest = slots !== undefined && formula.endsWith(slots) ? formula.slice(0, -slots.length) : formula,
    many = /^SUBTOTAL\(102,(.+)\)$/.exec(rest)
  if (many !== null) return { all: many[1] ?? '', hidden: 'many', cells }
  const [all = '', ...hidden] = rest.slice(6, -1).split(')-COUNT(')
  return { all, hidden, cells }
}
export function readBlock(at: CellsShown, top: number): ReadBlock | undefined {
  const kind = Object.entries(kindNames).find(([, said]) => said === text(at(top, 2)))?.[0],
    own = kind !== 'averages'
  if (text(at(top, 1)) !== marker || kind === undefined) return undefined
  const sources: Source[] = [],
    averages: Average[] = [],
    about = new Map<string, number>()
  let row = top + (own ? 3 : 2)
  for (; text(at(row, 1)) !== 'Row'; row++) {
    const title = text(at(row, 1)),
      [, value, third, fourth] = [1, 2, 3, 4].map((c) => at(row, c))
    if (title === '' || row - top > mostSources) return undefined
    if (title === titles.average)
      averages.push({ name: text(third), of: typeof fourth?.value === 'number' ? fourth.value - 1 : 'total' })
    else if (title === titles.labels || title === titles.numbers || title === titles.stacked)
      sources.push({ row, title, name: text(third), formula: value?.formula })
    else {
      const n = number(value),
        series = number(third)
      if (n !== undefined) about.set(title, n)
      if (title === titles.from && series !== undefined) about.set('series', series)
    }
  }
  const first = row + 1,
    levels = sources.filter((s) => s.title === titles.labels),
    numbers = sources.filter((s) => s.title !== titles.labels)
  let count = 0
  while (number(at(first + count, 1)) === count + 1) count++
  const rows = Array.from({ length: count }, (_, i) => first + i),
    start = 2 + levels.length + (levels.length > 1 ? 1 : 0)
  const joined = levels.length > 1 ? rows.map((r) => codesIn(at(r, 2 + levels.length)?.formula ?? '')) : []
  const given = (s: Source, column: number, ref: RegExp): Given => {
    const cells = own ? rows.map((r) => at(r, column)) : [],
      c = letters(column)
    return {
      name: s.name,
      values: cells.map((x) =>
        x?.formula === undefined ? (x?.value ?? null) : ref === textRef ? typedIn(x.formula) : null,
      ),
      formats: cells.map((x, i) =>
        ref === textRef && levels.length > 1 ? joined[i]?.get(`${c}${rows[i] ?? 0}`) : x?.format,
      ),
      run: runOf(
        s,
        own ? `-COUNT($${c}$${first}:$${c}$${first + count - 1})` : undefined,
        cells.map((x) => ref.exec(x?.formula ?? '')?.[1]),
      ),
    }
  }
  const named = (): PlanKind | undefined => {
    switch (kind) {
      case 'bridge':
        return {
          kind,
          opening: text(at(row, start + numbers.length + 4 + bridgeParts.length)) === 'Back from total',
          totals: rows.flatMap((r, i) => (text(at(r, start + numbers.length)) === 'total' ? [i] : [])),
        }
      case 'football_field':
        return { kind, middle: numbers.length > 2 }
      case 'gauge':
        return { kind, leftOut: about.get(titles.leftOut) }
      case 'stacked_totals':
        return { kind, stacked: numbers.flatMap((s, i) => (s.title === titles.stacked ? [i] : [])) }
      case 'growth':
        return {
          kind,
          series: (about.get('series') ?? 0) - 1,
          from: (about.get(titles.from) ?? 0) - 1,
          to: (about.get(titles.to) ?? 0) - 1,
          periods: about.get(titles.periods),
        }
      default:
        return { kind: 'averages' }
    }
  }
  const said = named(),
    plan: DataPlan | undefined =
      said === undefined || count === 0
        ? undefined
        : {
            name: text(at(top, 3)),
            count,
            about: said,
            averages,
            labels: levels.map((s, i) => given(s, 2 + i, textRef)),
            given: numbers.map((s, i) => given(s, start + i, slotRef)),
          }
  return plan === undefined || !sensible(plan) ? undefined : { plan, block: blockOf(plan, top) }
}
function sensible({ about, given, averages, count }: DataPlan): boolean {
  if (given.length === 0 || averages.some((a) => a.of !== 'total' && given[a.of] === undefined)) return false
  switch (about.kind) {
    case 'bridge':
    case 'gauge':
      return given.length === 1
    case 'football_field':
      return given.length === 2 || given.length === 3
    case 'growth':
      return (
        given[about.series] !== undefined &&
        about.from !== about.to &&
        Math.min(about.from, about.to) >= 0 &&
        Math.max(about.from, about.to) < count
      )
    case 'stacked_totals':
    case 'averages':
      return true
  }
}
