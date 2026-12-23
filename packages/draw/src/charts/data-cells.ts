import type { Value } from './chart-spec.ts'
import type { SourceRun } from './data-plan.ts'

export interface DataCell {
  readonly value?: Value
  readonly formula?: string
  readonly format?: string | undefined
  readonly heading?: true
}
export interface DataBlock {
  readonly rows: readonly (readonly DataCell[])[]
  readonly first: number
}
export const marker = 'Chart data'
export const about = 'A chart reads these cells. They are worked out from your sheets, so that the chart follows them'
const longestText = 250
export const typedText = (value: Value): string | undefined =>
  typeof value === 'number'
    ? `N(${value})`
    : (value ?? '').length > longestText
      ? undefined
      : `T("${(value ?? '').replaceAll('"', '""')}")`
export function typedIn(formula: string): Value {
  const [, words, number] = /T\("((?:[^"]|"")*)"\)|\bN\((-?[\d.eE+-]+)\)/.exec(formula) ?? []
  return number !== undefined
    ? Number(number)
    : words === undefined || words === ''
      ? null
      : words.replaceAll('""', '"')
}
export const rowsMissing = 'This chart leaves out rows that were added to its data',
  notInOrder = 'Low, middle and high are not in order: '
export const kindNames = {
  bridge: 'Bridge',
  football_field: 'Football field',
  stacked_totals: 'Stacked columns with totals',
  growth: 'Line with growth',
  gauge: 'Gauge',
  averages: 'Average lines',
} as const
export const titles = {
  left: 'Rows left out',
  labels: 'Labels',
  numbers: 'Numbers',
  stacked: 'Stacked numbers',
  from: 'Arrow from row',
  to: 'Arrow to row',
  periods: 'Periods',
  start: 'Start',
  end: 'End',
  rate: 'Growth a year',
  lift: 'Arrow stands above by',
  average: 'Average',
  leftOut: 'Series left out',
} as const
const longestCode = 200
export const withCode = (cell: string, code: string | undefined): string =>
  code === undefined || code === 'General' || code.length > longestCode
    ? cell
    : `TEXT(${cell},"${code.replaceAll('"', '""')}")`
export const codesIn = (formula: string): ReadonlyMap<string, string> =>
  new Map(
    [...formula.matchAll(/TEXT\(([^,()]+),"((?:[^"]|"")*)"\)/g)].map(([, cell, code]) => [
      (cell ?? '').replaceAll('$', ''),
      (code ?? '').replaceAll('""', '"'),
    ]),
  )

export const without = (name: 'COUNT' | 'SUM', { all, hidden }: SourceRun): string =>
  hidden === 'many'
    ? `SUBTOTAL(${name === 'COUNT' ? 102 : 109},${all})`
    : `${name}(${all})${hidden.map((group) => `-${name}(${group})`).join('')}`
