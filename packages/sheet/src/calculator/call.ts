import type { Scalar } from '../model/cell.ts'
import type { SheetFunction, Take } from '../values/define-function.ts'
import type { Desk } from '../values/desk.ts'
import { weighed } from '../values/long-text.ts'
import { toNumber, toText, toTruth } from '../values/reading.ts'
import {
  Block,
  Lambda,
  LeftOut,
  Range,
  Several,
  failed,
  failures,
  isFailure,
  type Each,
  type Value,
} from '../values/value.ts'
import { readsEachRange } from './array-inputs.data.ts'
import { isMany, shapeOf, spreadResults } from './spreading.ts'

export interface Frame {
  readonly references: readonly Value[]
  readonly words: Words | undefined
}
export interface Words {
  readonly name: string
  readonly value: Value
  readonly rest: Words | undefined
}
export type Run = (frame: Frame) => Value
interface Slot {
  readonly kind:
    'number' | 'strict' | 'text' | 'truth' | 'value' | 'values' | 'array' | 'arrays' | 'range' | 'lambda' | 'later'
  readonly skipped: boolean
}

const isOne = (kind: Slot['kind']): boolean =>
  kind === 'number' || kind === 'strict' || kind === 'text' || kind === 'truth' || kind === 'value'
function slot(take: Take): Slot {
  const word = take.replace(/[?*]+$/, ''),
    kind = (
      ['number', 'strict', 'text', 'truth', 'value', 'values', 'array', 'arrays', 'range', 'lambda', 'later'] as const
    ).find((k) => k === word)
  if (kind === undefined) throw new Error(`There is no way to take ${take}`)
  return { kind, skipped: take.endsWith('??') }
}
export function takeAt(f: SheetFunction, at: number): Take {
  const { takes, again } = f,
    own = takes[at] ?? (again.length > 0 ? again[(at - takes.length) % again.length] : takes.at(-1))
  if (own === undefined) throw new Error(`${f.name} takes no such input`)
  return own
}
export const fitsCount = (f: SheetFunction, count: number): boolean =>
  count >= f.least && count <= f.most && (f.again.length === 0 || (count - f.takes.length) % f.again.length === 0)

const converted = (kind: Slot['kind'], value: Scalar, desk: Desk, regional: boolean): Scalar =>
  kind === 'strict' && typeof value === 'boolean'
    ? failures.value
    : kind === 'number' || kind === 'strict'
      ? toNumber(value, desk.date1904, regional && typeof value === 'string' ? desk.currencyRegion() : 'US')
      : kind === 'truth'
        ? toTruth(value)
        : kind === 'text' && !isFailure(value)
          ? toText(value)
          : value
const blockFor = (desk: Desk, value: Value): Block =>
  isMany(value) ? desk.block(value) : new Block(1, 1, [desk.one(value)])
const inRange = (value: Scalar): Scalar =>
  typeof value === 'number' && !Number.isFinite(value) ? failures.number : value
function finite(value: Value): Value {
  if (typeof value === 'number') return Number.isFinite(value) ? value : failures.number
  if (!(value instanceof Block)) return value
  const { rows, columns, values, rest } = value.filled
  return values.every((v) => v === inRange(v)) && rest === inRange(rest)
    ? value
    : new Block(value.rows, value.columns, values.map(inRange), { rows, columns, rest: inRange(rest) })
}
const holdsOne = (value: Value): boolean => value instanceof Block && value.rows === 1 && value.columns === 1
const firstOf = (desk: Desk, value: Value): Scalar =>
  value instanceof Range ? desk.read(value, 0, 0) : value instanceof Block ? value.at(0, 0) : desk.one(value)
export const takesOne = (f: SheetFunction, at: number): boolean => isOne(slot(takeAt(f, at)).kind)
export const readsRange = (f: SheetFunction, at: number): boolean => {
  const { kind } = slot(takeAt(f, at))
  return kind === 'range' || ((kind === 'values' || kind === 'arrays') && readsEachRange.has(f.name))
}
export type Spreads = 'every' | 'lists' | 'none'
export function callOf(f: SheetFunction, inputs: readonly Run[], spreads: Spreads, desk: Desk): Run {
  const regional = f.asks.includes('currency region')
  const slots = inputs.map((_, i) => slot(takeAt(f, i))),
    starred = f.takes.at(-1)?.endsWith('*') === true,
    fixed = starred ? f.takes.length - 1 : f.takes.length,
    group = f.again.length
  const arranged = (taken: readonly unknown[]): readonly unknown[] => {
    if (starred) return [...taken.slice(0, fixed), taken.slice(fixed)]
    if (group === 0) return taken
    const groups: (readonly unknown[])[] = []
    for (let i = fixed; i < taken.length; i += group) groups.push(taken.slice(i, i + group))
    return [...taken.slice(0, fixed), groups]
  }
  return (frame) => {
    desk.spend(1)
    const taken: unknown[] = [],
      many: { readonly at: number; readonly value: Value; readonly each?: Each }[] = []
    for (const [i, { kind, skipped }] of slots.entries()) {
      const run = inputs[i]
      if (run === undefined) break
      if (kind === 'later') {
        let found: { readonly value: Value } | undefined
        taken.push((): Value => (found ??= { value: run(frame) }).value)
        continue
      }
      const value = run(frame)
      if (value instanceof Block) desk.spend((value.filled.rows * value.filled.columns) / 8)
      const each = value instanceof Block && readsRange(f, i) ? value.each : undefined
      if (each !== undefined && value instanceof Block) {
        many.push({ at: i, value: new Block(each.rows, each.columns, Array.from(each.values.keys())), each })
        taken.push(undefined)
      } else if (skipped && value instanceof LeftOut) taken.push(undefined)
      else if (kind === 'strict' && ((value instanceof Range && !value.single) || value instanceof Several))
        return failures.value
      else if (isOne(kind)) {
        const whole = f.gives === 'block' && holdsOne(value)
        if (!whole && ((spreads === 'every' && isMany(value)) || (spreads === 'lists' && value instanceof Block))) {
          many.push({ at: i, value })
          taken.push(undefined)
          continue
        }
        const read = converted(kind, desk.one(value), desk, regional)
        if (kind === 'value' || !isFailure(read)) {
          taken.push(read)
          continue
        }
        if (many.length === 0) return read
        many.push({ at: i, value: read })
        taken.push(undefined)
      } else if (kind === 'values' || kind === 'arrays') taken.push(value)
      else if (kind === 'array') taken.push(desk.block(value))
      else if ((kind === 'range' && value instanceof Range) || (kind === 'lambda' && value instanceof Lambda))
        taken.push(value)
      else return failed(value) ? value : failures.value
    }
    if (many.length === 0) return weighed(desk, finite(f.calculate(desk, arranged(taken))))
    const eachTime =
      1 + taken.reduce((sum: number, t) => sum + (t instanceof Block ? (t.filled.rows * t.filled.columns) / 8 : 0), 0)
    const blocks = many.map((m) => blockFor(desk, m.value)),
      ranges: Value[] = []
    const once = (values: readonly Scalar[]): Value => {
      desk.spend(eachTime)
      const all = [...taken]
      for (const [j, { at, each }] of many.entries()) {
        const picked = values[j] ?? null
        if (each !== undefined) {
          const range = typeof picked === 'number' ? (each.values[picked] ?? failures.missing) : picked
          if (!(range instanceof Range)) return failed(range) ? range : failures.value
          all[at] = range
          continue
        }
        const kind = slots[at]?.kind ?? 'value',
          read = converted(kind, picked, desk, regional)
        if (kind !== 'value' && isFailure(read)) return read
        all[at] = read
      }
      const result = weighed(desk, finite(f.calculate(desk, arranged(all))))
      return f.gives === 'block' ? firstOf(desk, result) : result
    }
    if (f.gives !== 'range') return spreadResults(desk, blocks, once)
    const together = spreadResults(desk, blocks, (values) => {
        const result = once(values)
        ranges.push(result)
        return result
      }),
      { rows, columns } = shapeOf(blocks)
    return ranges.length === rows * columns && ranges.some((r) => r instanceof Range)
      ? together.withEach({ rows, columns, values: ranges })
      : together
  }
}
