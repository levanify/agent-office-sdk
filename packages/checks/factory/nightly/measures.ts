import { Schema } from 'effect'
import { taking } from '@office/core'

const units = ['ms', 'kB', 'MB', 'bytes'] as const
type Unit = (typeof units)[number]
export interface Measure {
  readonly name: string
  readonly value: number
  readonly unit: Unit
}
export const Night = taking({
  at: Schema.String,
  commit: Schema.String,
  quiet: Schema.Boolean,
  measures: Schema.Array(taking({ name: Schema.String, value: Schema.Finite, unit: Schema.Literals(units) })),
})
export type Night = typeof Night.Type

export function measuresIn(step: string, out: string): readonly Measure[] {
  const seen = new Map<string, number>()
  return out.split('\n').flatMap((line) => {
    const name = `${step}: ${line.trim().replaceAll(/[\d.,]*\d/g, 'n')}`,
      found = [...line.matchAll(/(\d[\d,]*(?:\.\d+)?) ?(ms|kB|MB|bytes)\b/g)]
    if (found.length === 0) return []
    const time = (seen.get(name) ?? 0) + 1
    seen.set(name, time)
    return found.map(([, value = '', unit], i) => ({
      name: `${name}${time === 1 ? '' : ` (line ${time})`}${found.length === 1 ? '' : ` (number ${i + 1})`}`,
      value: Number(value.replaceAll(',', '')),
      unit: units.find((u) => u === unit) ?? 'ms',
    }))
  })
}
const middle = (values: readonly number[]): number =>
  [...values].sort((a, b) => a - b)[values.length >> 1] ?? Number.NaN
const enough: Readonly<Record<Unit, { readonly times: number; readonly more: number }>> = {
  ms: { times: 1.25, more: 5 },
  kB: { times: 1.05, more: 20 },
  MB: { times: 1.1, more: 1 },
  bytes: { times: 1.05, more: 20_000 },
}

export interface Worse {
  readonly name: string
  readonly was: number
  readonly now: number
  readonly unit: Unit
  readonly since: 'the last nights' | 'the first night' | 'the last release'
}
export function worse(earlier: readonly Night[], tonight: Night): readonly Worse[] {
  return tonight.measures.flatMap(({ name, value, unit }): readonly Worse[] => {
    const before = earlier
        .filter((night) => unit !== 'ms' || night.quiet)
        .flatMap((night) => night.measures.filter((m) => m.name === name && m.unit === unit).map((m) => m.value)),
      { times, more } = enough[unit]
    if (before.length === 0 || (unit === 'ms' && !tonight.quiet)) return []
    const last = middle(before.slice(-5)),
      first = middle(before.slice(0, 3)),
      grew = (was: number, factor: number): boolean => value > was * factor && value - was > more
    return grew(last, times)
      ? [{ name, was: last, now: value, unit, since: 'the last nights' }]
      : grew(first, times * 1.1)
        ? [{ name, was: first, now: value, unit, since: 'the first night' }]
        : []
  })
}
export function worseThanRelease(release: Night | undefined, tonight: Night): readonly Worse[] {
  if (release === undefined) return []
  return tonight.measures.flatMap(({ name, value, unit }): readonly Worse[] => {
    const was = release.measures.find((m) => m.name === name && m.unit === unit)?.value,
      { times, more } = enough[unit]
    return was === undefined ||
      (unit === 'ms' && !(tonight.quiet && release.quiet)) ||
      value <= was * times ||
      value - was <= more
      ? []
      : [{ name, was, now: value, unit, since: 'the last release' }]
  })
}
