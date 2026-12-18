import { refuse, type Refusal } from '@office/core'
import type { Data, Name, RowLabels, Rows, Value } from './chart-spec.ts'

export interface NewSeries { readonly name?: Name | undefined; readonly values: Data }
export interface NewDots { readonly name?: Name | undefined; readonly keys?: readonly number[] | undefined; readonly x: Data; readonly y: Data; readonly size?: Data | undefined; readonly texts?: { readonly texts: readonly (string | null)[]; readonly from?: string | undefined } | undefined }
export interface NewTable { readonly kind: 'table'; readonly labels: RowLabels; readonly series: readonly NewSeries[]; readonly keys?: readonly number[] | undefined }
export type NewData = NewTable | { readonly kind: 'dots'; readonly series: readonly NewDots[] }

const tidy = (v: Value): Value => (v === '' ? null : v)
const padded = (values: readonly Value[], count: number): readonly Value[] => Array.from({ length: count }, (_, i) => tidy(values[i] ?? null))
export const isNumber = (v: Value): boolean => typeof v === 'number' && Number.isFinite(v)
export const paddedData = (data: Data, count: number): Data => ({ ...data, values: padded(data.values, count), formats: data.formats?.filter(([i]) => i < count) })

export function checkedData(data: NewData): NewData | Refusal<'no_numbers' | 'different_lengths' | 'invalid'> {
  if (data.series.length === 0) return refuse('no_numbers', 'A chart needs at least one series')
  if (data.kind === 'dots') {
    for (const s of data.series) {
      if (s.x.values.length !== s.y.values.length || (s.size !== undefined && s.size.values.length !== s.y.values.length)) return refuse('different_lengths', `${s.name?.text ?? 'A series'} has ${s.x.values.length} values for x and ${s.y.values.length} for y. Each point needs both`)
      if (!s.y.values.some(isNumber)) return refuse('no_numbers', `${s.name?.text ?? 'A series'} has no numbers`)
    }
    return { kind: 'dots', series: data.series.map((s) => ({ ...s, x: paddedData(s.x, s.x.values.length), y: paddedData(s.y, s.y.values.length), name: cleanName(s.name) })) }
  }
  const count = data.series.reduce((most, s) => Math.max(most, s.values.values.length), 0), labelled = Math.max(0, ...data.labels.levels.map((l) => l.length))
  if (!data.series.some((s) => s.values.values.some(isNumber))) return refuse('no_numbers', 'There are no numbers to draw')
  if (labelled > count && data.series.every((s) => s.values.values.length < labelled)) return refuse('different_lengths', `There are ${labelled} labels and ${count} values in each series`)
  if (labelled > 0 && labelled < count) return refuse('different_lengths', `There are ${labelled} labels and ${count} values in each series`)
  const short = data.series.find((s) => s.values.values.length !== count)
  if (short !== undefined) return refuse('different_lengths', `${short.name?.text ?? 'A series'} has ${short.values.values.length} values and another has ${count}`)
  const levels = data.labels.levels.map((l) => padded(l, count)), empty = levels.every((l) => l.every((v) => v === null))
  const labels: RowLabels = empty && data.labels.from === undefined ? { kind: 'none', levels: [] } : { ...data.labels, levels }
  return { ...data, labels, series: data.series.map((s) => ({ name: cleanName(s.name), values: paddedData(s.values, count) })) }
}
const cleanName = (name: Name | undefined): Name | undefined => (name === undefined || (name.text.trim() === '' && name.from === undefined) ? undefined : name)

const nameOfRow = (labels: RowLabels, i: number): string | undefined => { const all = labels.levels.map((l) => l[i] ?? null); return all.every((v) => v === null) ? undefined : JSON.stringify(all) }
export function keptKeys(before: Rows, labels: RowLabels, count: number, next: number): { readonly keys: readonly number[]; readonly next: number } {
  const known = new Map<string, number>(), twice = new Set<string>()
  for (const [i, key] of before.keys.entries()) {
    const name = nameOfRow(before.labels, i)
    if (name === undefined) continue
    if (known.has(name)) twice.add(name)
    known.set(name, key)
  }
  const named = known.size > 0 && labels.levels.length > 0, used = new Set<number>()
  let free = next
  const keys = Array.from({ length: count }, (_, i) => {
    const name = nameOfRow(labels, i), same = named ? (name === undefined || twice.has(name) ? undefined : known.get(name)) : before.keys[i]
    const key = same === undefined || used.has(same) ? free++ : same
    used.add(key)
    return key
  })
  return { keys, next: free }
}
