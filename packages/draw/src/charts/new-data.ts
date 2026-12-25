import { withHeadings } from './formats-of-values.ts'
import { refuse, type Refusal } from '@office/core'
import type { Data, Name, RowLabels, Rows, Value } from './chart-spec.ts'
import { largest } from './largest.ts'

export interface Cells {
  readonly address: string
  readonly waits: boolean
}
export interface NewSeries {
  readonly number?: number | undefined
  readonly name?: Name | undefined
  readonly values: Data
  readonly cells?: Cells | undefined
}
export interface NewDots {
  readonly number?: number | undefined
  readonly name?: Name | undefined
  readonly keys?: readonly number[] | undefined
  readonly x: Data
  readonly y: Data
  readonly size?: Data | undefined
  readonly cells?: Cells | undefined
  readonly texts?: { readonly texts: readonly (string | null)[]; readonly from?: string | undefined } | undefined
}
export interface NewTable {
  readonly kind: 'table'
  readonly byMember?: boolean
  readonly labels: RowLabels
  readonly series: readonly NewSeries[]
  readonly keys?: readonly number[] | undefined
}
export type NewData = NewTable | { readonly kind: 'dots'; readonly series: readonly NewDots[] }

const tidy = (v: Value): Value => (v === '' ? null : v)
const padded = (values: readonly Value[], count: number): readonly Value[] =>
  Array.from({ length: count }, (_, i) => tidy(values[i] ?? null))
export const isNumber = (v: Value): boolean => typeof v === 'number' && Number.isFinite(v)
export const paddedData = (data: Data, count: number): Data => ({
  ...data,
  values: padded(data.values, count),
  formats: data.formats?.filter(([i]) => i < count),
})

export const hasNumbers = (values: Data, cells: Cells | undefined): boolean =>
  cells?.waits === true || values.values.some(isNumber)
export function withoutNumbers(
  all: readonly { readonly name?: Name | undefined; readonly cells?: Cells | undefined }[],
): Refusal<'no_numbers'> {
  const places = [...new Set(all.flatMap((s) => (s.cells === undefined ? [] : [s.cells.address])))],
    said = places.slice(0, 3).join(', '),
    [only] = all
  if (places.length > 0)
    return refuse(
      'no_numbers',
      `${said}${places.length > 3 ? ` and ${places.length - 3} more` : ''} ${places.length === 1 ? 'holds' : 'hold'} no numbers and no formulas, so there is nothing to draw. Check the cells, or fill them first`,
    )
  return refuse(
    'no_numbers',
    all.length === 1 && only?.name !== undefined && only.name.text !== ''
      ? `${only.name.text} has no numbers`
      : 'There are no numbers to draw',
  )
}
export function checkedData(data: NewData): NewData | Refusal<'no_numbers' | 'different_lengths' | 'invalid'> {
  if (data.series.length === 0) return refuse('no_numbers', 'A chart needs at least one series')
  if (data.kind === 'dots') {
    for (const s of data.series) {
      if (
        s.x.values.length !== s.y.values.length ||
        (s.size !== undefined && s.size.values.length !== s.y.values.length)
      )
        return refuse(
          'different_lengths',
          `${s.name?.text ?? 'A series'} has ${s.x.values.length} values for x and ${s.y.values.length} for y. Each point needs both`,
        )
      if (!hasNumbers(s.y, s.cells)) return withoutNumbers([s])
    }
    return {
      kind: 'dots',
      series: data.series.map((s) => ({
        ...s,
        x: paddedData(s.x, s.x.values.length),
        y: paddedData(s.y, s.y.values.length),
        name: cleanName(s.name),
      })),
    }
  }
  const count = data.series.reduce((most, s) => Math.max(most, s.values.values.length), 0),
    labelled = largest(data.labels.levels.map((l) => l.length))
  if (!data.series.some((s) => hasNumbers(s.values, s.cells))) return withoutNumbers(data.series)
  if (labelled > count && data.series.every((s) => s.values.values.length < labelled))
    return refuse('different_lengths', `There are ${labelled} labels and ${count} values in each series`)
  if (labelled > 0 && labelled < count)
    return refuse('different_lengths', `There are ${labelled} labels and ${count} values in each series`)
  const short = data.series.find((s) => s.values.values.length !== count)
  if (short !== undefined)
    return refuse(
      'different_lengths',
      `${short.name?.text ?? 'A series'} has ${short.values.values.length} values and another has ${count}. Give ranges of one length, or add the shorter series afterwards with addSeries`,
    )
  const levels = data.labels.levels.map((l) => padded(l, count)),
    empty = levels.every((l) => l.every((v) => v === null))
  const labels: RowLabels =
    empty && data.labels.from === undefined ? { kind: 'none', levels: [] } : { ...data.labels, levels }
  return {
    ...data,
    labels,
    series: data.series.map((s) => ({
      number: s.number,
      name: cleanName(s.name),
      cells: s.cells,
      values: paddedData(s.values, count),
    })),
  }
}
const cleanName = (name: Name | undefined): Name | undefined =>
  name === undefined || (name.text.trim() === '' && name.from === undefined) ? undefined : name

const nameOfRow = (labels: RowLabels, i: number): string | undefined => {
  const all = labels.levels.map((l) => l[i] ?? null)
  return all.every((v) => v === null) ? undefined : JSON.stringify(all.map((v) => (v === null ? null : String(v))))
}
export function keptKeys(
  before: Rows,
  labels: RowLabels,
  count: number,
  next: number,
): { readonly keys: readonly number[]; readonly next: number } {
  const prior = withHeadings(before.labels, 'identity'),
    incoming = withHeadings(labels, 'identity')
  const known = new Map<string, number>(),
    twice = new Set<string>()
  for (const [i, key] of before.keys.entries()) {
    const name = nameOfRow(prior, i)
    if (name === undefined) continue
    if (known.has(name)) twice.add(name)
    known.set(name, key)
  }
  const named = known.size > 0 && labels.levels.length > 0,
    used = new Set<number>()
  let free = next
  const keys = Array.from({ length: count }, (_, i) => {
    const name = nameOfRow(incoming, i),
      same = named ? (name === undefined || twice.has(name) ? undefined : known.get(name)) : before.keys[i]
    const key = same === undefined || used.has(same) ? free++ : same
    used.add(key)
    return key
  })
  return { keys, next: free }
}
