import { errorCodes, type Scalar } from '../model/cell.ts'
import type { SheetFunction } from '../values/define-function.ts'
import { Block, LeftOut, Range, type Value } from '../values/value.ts'
import { readsEachRange } from './array-inputs.data.ts'
import { calledWith, slotAt, type Slot } from './call.ts'
import type { LentDesk } from './lent-desk.ts'
import { pointingFunctions } from './repeatable-functions.data.ts'

const kinds: readonly Slot['kind'][] = [
    'number',
    'strict',
    'text',
    'truth',
    'value',
    'values',
    'array',
    'arrays',
    'range',
  ],
  wordBytes = 8,
  headed = 6,
  answerHeaded = 3
export interface LendingRoom {
  readonly words: (count: number) => DataView
  readonly valueOf: (tag: number, bits: number) => Scalar
  readonly numberOf: (text: string) => number
}
const isLendable = ({ name, asks, looks, gives, takes, again }: SheetFunction): boolean =>
  asks.length === 0 &&
  looks === 'where its inputs say' &&
  gives !== 'range' &&
  !pointingFunctions.has(name) &&
  !readsEachRange.has(name) &&
  [...takes, ...again].every((take) => !take.startsWith('later') && !take.startsWith('lambda'))

export class LentFunctions {
  readonly #desk: LentDesk
  readonly #all: SheetFunction[] = []
  readonly #numbers = new Map<string, number>()
  constructor(desk: LentDesk) {
    this.#desk = desk
  }
  codeOf(f: SheetFunction, count: number): readonly number[] | undefined {
    if (!isLendable(f)) return undefined
    const number = this.#numbers.get(f.name) ?? this.#all.push(f) - 1
    this.#numbers.set(f.name, number)
    const slots = Array.from({ length: count }, (_, i) => slotAt(f, i))
    return [
      number,
      Number(f.gives === 'block'),
      count,
      ...slots.map(({ kind, skipped }) => kinds.indexOf(kind) * 2 + Number(skipped)),
    ]
  }
  readonly lend = (count: number, room: LendingRoom): number => {
    const given = room.words(count),
      words = new DataView(given.buffer.slice(given.byteOffset, given.byteOffset + given.byteLength)),
      at = (i: number): number => words.getUint32(i * wordBytes, true),
      f = this.#all[at(0)]
    if (f === undefined) return 0
    let next = headed
    const scalar = (): Scalar => {
        const tag = at(next),
          place = next + 1
        next += 2
        return tag === 1 ? words.getFloat64(place * wordBytes, true) : room.valueOf(tag, at(place))
      },
      number = (): number => at(next++),
      value = (): Value | undefined => {
        switch (number()) {
          case 1:
            return scalar()
          case 2:
            return new LeftOut()
          case 3:
            return new Range(number(), number(), number(), number(), number())
          case 4: {
            const rows = number(),
              columns = number(),
              values: Scalar[] = []
            for (let i = 0; i < rows * columns; i++) values.push(scalar())
            return new Block(rows, columns, values)
          }
          default:
            return undefined
        }
      },
      taken = Array.from({ length: at(1) }, value),
      place = { sheet: at(2), row: at(3), column: at(4), isPlain: at(5) !== 0 },
      found = this.#desk.lend(place, () =>
        calledWith(
          f,
          this.#desk,
          taken.map((value, i) =>
            value !== undefined && slotAt(f, i).kind === 'array' ? this.#desk.block(value) : value,
          ),
        ),
      )
    return this.#told(found, room)
  }
  #told(found: Value | undefined, room: LendingRoom): number {
    if (found === undefined) return 0
    const isBlock = found instanceof Block
    if (typeof found === 'object' && found !== null && !isBlock && !('error' in found)) return 0
    const values = isBlock ? found.values : [found],
      numbers = values.map((value) =>
        typeof value === 'string'
          ? room.numberOf(value)
          : typeof value === 'object' && value !== null
            ? errorCodes.indexOf(value.error)
            : Number(value),
      ),
      count = answerHeaded + values.length * 2,
      words = room.words(count)
    words.setFloat64(0, 0, true)
    words.setFloat64(wordBytes, 0, true)
    words.setFloat64(2 * wordBytes, this.#desk.work, true)
    if (isBlock) {
      words.setUint32(0, found.rows, true)
      words.setUint32(wordBytes, found.columns, true)
    }
    for (const [i, value] of values.entries()) {
      const from = (answerHeaded + i * 2) * wordBytes,
        bits = numbers[i] ?? 0
      words.setFloat64(from, 0, true)
      words.setUint32(from, tagOf(value), true)
      words.setFloat64(from + wordBytes, typeof value === 'number' ? bits : 0, true)
      if (typeof value !== 'number') words.setUint32(from + wordBytes, bits, true)
    }
    return count
  }
}
const tagOf = (value: Scalar): number =>
  value === null
    ? 0
    : typeof value === 'number'
      ? 1
      : typeof value === 'boolean'
        ? 2
        : typeof value === 'string'
          ? 3
          : 4
