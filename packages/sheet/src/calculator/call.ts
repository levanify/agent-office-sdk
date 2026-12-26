import type { ErrorValue, Scalar } from '../model/cell.ts'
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
import { pointingFunctions, repeatableFunctions } from './repeatable-functions.data.ts'
import { chosen } from './choosing.ts'
import type { Bench } from './shared-steps.ts'
import { isMany, shapeOf, spreadResults } from './spreading.ts'

export interface References {
  readonly at: (place: number) => Value | undefined
  readonly one?: (place: number) => Scalar | undefined
}
export interface Frame {
  readonly references: References
  readonly words: Words | undefined
}
export interface Words {
  readonly name: string
  readonly value: Value
  readonly rest: Words | undefined
}
export type Run = (frame: Frame) => Value
export interface Slot {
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
export const slotAt = (f: SheetFunction, at: number): Slot => slot(takeAt(f, at))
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
  return value.isFinite
    ? value
    : new Block(value.rows, value.columns, values.map(inRange), { rows, columns, rest: inRange(rest) })
}
const plainOr = (taken: unknown, otherwise: ErrorValue): Scalar =>
  taken === null || typeof taken === 'number' || typeof taken === 'string' || typeof taken === 'boolean'
    ? taken
    : otherwise
const isReady = (kind: Slot['kind'], value: Value): boolean =>
  typeof value === 'number'
    ? kind === 'number' || kind === 'value' || kind === 'values' || kind === 'strict'
    : (typeof value === 'string' || value === null) && kind === 'value'
const read = (desk: Desk, value: Value): void => {
  if (value instanceof Block) desk.spend((value.filled.rows * value.filled.columns) / 8)
  else weighed(desk, value)
}
function made(desk: Desk, value: Value): Value {
  if (value instanceof Block) desk.spend(value.isKnownFinite ? 1 : value.filled.values.length / 8)
  return weighed(desk, finite(value))
}
function arrangedFor({ takes, again }: SheetFunction, taken: readonly unknown[]): readonly unknown[] {
  const starred = takes.at(-1)?.endsWith('*') === true,
    fixed = starred ? takes.length - 1 : takes.length,
    group = again.length
  if (starred) return fixed === 0 ? [taken] : [...taken.slice(0, fixed), taken.slice(fixed)]
  if (group === 0) return taken
  const groups: (readonly unknown[])[] = []
  for (let i = fixed; i < taken.length; i += group) groups.push(taken.slice(i, i + group))
  return [...taken.slice(0, fixed), groups]
}
export const calledWith = (f: SheetFunction, desk: Desk, taken: readonly unknown[]): Value =>
  made(desk, f.calculate(desk, arrangedFor(f, taken)))
const holdsOne = (value: Value): boolean => value instanceof Block && value.rows === 1 && value.columns === 1
const firstOf = (desk: Desk, value: Value): Scalar =>
  value instanceof Range ? desk.read(value, 0, 0) : value instanceof Block ? value.at(0, 0) : desk.one(value)
export const takesOne = (f: SheetFunction, at: number): boolean => isOne(slot(takeAt(f, at)).kind)
export const readsOnlyOne = (f: SheetFunction, at: number): boolean =>
  takesOne(f, at) && slot(takeAt(f, at)).kind !== 'strict' && f.gives !== 'block' && !pointingFunctions.has(f.name)
export const readsRange = (f: SheetFunction, at: number): boolean => {
  const { kind } = slot(takeAt(f, at))
  return kind === 'range' || ((kind === 'values' || kind === 'arrays') && readsEachRange.has(f.name))
}
export type Spreads = 'every' | 'lists' | 'none'
export function callOf(f: SheetFunction, inputs: readonly Run[], spreads: Spreads, desk: Bench): Run {
  const regional = f.asks.includes('currency region')
  const slots = inputs.map((_, i) => slot(takeAt(f, i))),
    reads = inputs.map((_, i) => readsRange(f, i)),
    isIf = f.name === 'IF',
    isPointing = pointingFunctions.has(f.name),
    isRepeatable = repeatableFunctions.has(f.name)
  const [test, whenTrue, whenFalse] = inputs
  const called = (frame: Frame, first?: Value): Value => {
    const taken: unknown[] = []
    let many: { readonly at: number; readonly value: Value; readonly each?: Each }[] | undefined,
      laters: (() => Value)[] | undefined
    for (let i = 0; i < slots.length; i++) {
      const run = inputs[i],
        own = slots[i]
      if (run === undefined || own === undefined) break
      const { kind, skipped } = own
      if (kind === 'later') {
        let found: { readonly value: Value } | undefined
        const later = (): Value => (found ??= { value: run(frame) }).value
        taken.push(later)
        if (isIf) (laters ??= []).push(later)
        continue
      }
      const value = i === 0 && first !== undefined ? first : run(frame)
      if (isReady(kind, value)) {
        taken.push(value)
        continue
      }
      if (!isPointing) read(desk, value)
      const each = value instanceof Block && reads[i] === true ? value.each : undefined
      if (each !== undefined && value instanceof Block) {
        ;(many ??= []).push({ at: i, value: new Block(each.rows, each.columns, Array.from(each.values.keys())), each })
        taken.push(undefined)
      } else if (skipped && value instanceof LeftOut) taken.push(undefined)
      else if (kind === 'strict' && ((value instanceof Range && !value.single) || value instanceof Several))
        return failures.value
      else if (isOne(kind)) {
        const whole = f.gives === 'block' && holdsOne(value)
        if (!whole && ((spreads === 'every' && isMany(value)) || (spreads === 'lists' && value instanceof Block))) {
          ;(many ??= []).push({ at: i, value })
          taken.push(undefined)
          continue
        }
        const read = converted(kind, desk.one(value), desk, regional)
        if (kind === 'value' || !isFailure(read)) {
          taken.push(read)
          continue
        }
        if (many === undefined) return read
        many.push({ at: i, value: read })
        taken.push(undefined)
      } else if (kind === 'values' || kind === 'arrays') taken.push(value)
      else if (kind === 'array') taken.push(desk.block(value))
      else if ((kind === 'range' && value instanceof Range) || (kind === 'lambda' && value instanceof Lambda))
        taken.push(value)
      else return failed(value) ? value : failures.value
    }
    if (many === undefined) return calledWith(f, desk, taken)
    const wide = many
    const eachTime =
      1 + taken.reduce((sum: number, t) => sum + (t instanceof Block ? (t.filled.rows * t.filled.columns) / 8 : 0), 0)
    const blocks = wide.map((m) => blockFor(desk, m.value)),
      kinds = wide.map(({ at }) => slots[at]?.kind ?? 'value'),
      ranges: Value[] = []
    const once = (values: readonly Scalar[]): Value => {
      desk.spend(eachTime)
      const all = [...taken]
      for (let j = 0; j < wide.length; j++) {
        const own = wide[j]
        if (own === undefined) break
        const { at, each } = own,
          picked = weighed(desk, values[j] ?? null)
        if (each !== undefined) {
          const range = typeof picked === 'number' ? (each.values[picked] ?? failures.missing) : picked
          if (!(range instanceof Range)) return failed(range) ? range : failures.value
          all[at] = range
          continue
        }
        const kind = kinds[j] ?? 'value',
          read = converted(kind, picked, desk, regional)
        if (kind !== 'value' && isFailure(read)) return read
        all[at] = read
      }
      const result = calledWith(f, desk, all)
      return f.gives === 'block' ? firstOf(desk, result) : result
    }
    const [tests] = blocks,
      [yes, no] = laters ?? []
    if (isIf && wide.length === 1 && wide[0]?.at === 0 && tests !== undefined && yes !== undefined) {
      const picked = chosen(desk, tests, yes, no ?? ((): Value => false))
      if (picked !== undefined) return picked
    }
    if (f.gives !== 'range') {
      const make = (): Block => spreadResults(desk, blocks, once)
      return isRepeatable
        ? desk.steps.of(
            desk,
            `${f.name}${desk.date1904 ? 'd' : ''}`,
            taken.map((t, i) => {
              const j = wide.findIndex((m) => m.at === i)
              return j < 0 ? plainOr(t, failures.value) : (blocks[j] ?? null)
            }),
            make,
          )
        : make()
    }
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
  if (isIf && test !== undefined && whenTrue !== undefined)
    return (frame) => {
      desk.spend(1)
      const value = test(frame)
      if (typeof value === 'object' && value !== null) return called(frame, value)
      const truth = toTruth(value)
      if (typeof truth !== 'boolean') return truth
      return weighed(desk, finite(truth ? whenTrue(frame) : whenFalse === undefined ? false : whenFalse(frame)))
    }
  return (frame) => {
    desk.spend(1)
    return called(frame)
  }
}
