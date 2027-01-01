import { Schema } from 'effect'
import {
  taking,
  Amount,
  UserText,
  defineEdit,
  defineInverse,
  defineType,
  placeFrom,
  record,
  refuse,
  undoWith,
} from '@office/core'
import { Margin, type HasMargin } from '@office/draw'

export interface Reader extends HasMargin {
  readonly values: ReadonlyMap<string, number>
  readonly total: number
}
export class Page implements Reader {
  readonly margin = new Margin()
  readonly #values: Map<string, number>
  #total: number
  constructor(values: ReadonlyMap<string, number>, total: number) {
    this.#values = new Map(values)
    this.#total = total
  }
  get values(): ReadonlyMap<string, number> {
    return this.#values
  }
  get total(): number {
    return this.#total
  }
  readonly anchorFor = (address: string): UserText => Schema.decodeUnknownSync(UserText)(address)
  readonly addressOf = (anchor: UserText): string =>
    anchor.startsWith('line ')
      ? `line ${[...this.#values.keys()].sort((a, b) => (a < b ? -1 : 1)).indexOf(anchor.slice(5)) + 1}`
      : anchor
  readonly put = (key: string, value: number | null): number | undefined => {
    const before = this.#values.get(key)
    if (value === null) this.#values.delete(key)
    else this.#values.set(key, value)
    return before
  }
  readonly putTotal = (total: number): number => {
    const before = this.#total
    this.#total = total
    return before
  }
}
const Put = record({ key: UserText, value: Schema.NullOr(Amount) })
const put = defineInverse<Reader, Page>()({
  name: 'put',
  version: 1,
  stored: Put,
  refuses: [],
  check: () => undefined,
  touches: (_s, e) => [{ writes: placeFrom(e.key), what: 'content' }],
  apply: (state, e) => change(state, e.key, e.value),
})
function change(state: Page, key: UserText, value: number | null): ReturnType<typeof undoWith<Page, typeof Put.Type>> {
  const before = state.put(key, value)
  return undoWith(put, { key, value: before === undefined ? null : Schema.decodeUnknownSync(Amount)(before) })
}
const write = defineEdit<Reader, Page>()({
  name: 'write',
  version: 1,
  role: 'editor',
  says: 'Writes a number',
  input: taking({ key: Schema.String, value: Schema.Finite }),
  stored: Put,
  refuses: [],
  resolve: (_s, i) => ({
    key: Schema.decodeUnknownSync(UserText)(i.key),
    value: Schema.decodeUnknownSync(Amount)(i.value),
  }),
  check: () => undefined,
  touches: (_s, e) => [{ writes: placeFrom(e.key), what: 'content' }],
  apply: (state, e) => change(state, e.key, e.value),
  example: { key: 'a', value: 1 },
})
const append = defineEdit<Reader, Page>()({
  name: 'append',
  version: 1,
  role: 'editor',
  says: 'Adds a line',
  input: taking({ value: Schema.Finite }),
  stored: Put,
  refuses: ['taken'],
  resolve: (_s, i, context) => ({
    key: Schema.decodeUnknownSync(UserText)(context.ids.next()),
    value: Schema.decodeUnknownSync(Amount)(i.value),
  }),
  check: (state, e) => (state.values.has(e.key) ? refuse('taken', 'This line is there already') : undefined),
  touches: (_s, e) => [{ writes: placeFrom(e.key), what: 'content' }],
  apply: (state, e) => change(state, e.key, e.value),
  example: { value: 1 },
})
const quote = defineEdit<Reader, Page>()({
  name: 'quote',
  version: 1,
  role: 'editor',
  says: 'Takes a number from another file',
  input: taking({ key: Schema.String, from: Schema.String }),
  stored: Put,
  refuses: ['gone'],
  resolve: (_s, i, context) => {
    const from = context.linked(i.from, 'A1'),
      first = from === undefined || from === 'gone' ? undefined : from.rows[0]?.[0]
    return first?.kind === 'number'
      ? { key: Schema.decodeUnknownSync(UserText)(i.key), value: first.number }
      : refuse('gone', 'Nothing is there')
  },
  check: () => undefined,
  touches: (_s, e) => [{ writes: placeFrom(e.key), what: 'content' }],
  apply: (state, e) => change(state, e.key, e.value),
  example: { key: 'a', from: 'a_1' },
})
export const page = defineType<Reader, Page>()({
  name: 'page',
  edits: [write, append, quote],
  inverses: [put],
  empty: () => new Uint8Array(),
  open: (bytes) => {
    const [values, total] = Schema.decodeUnknownSync(
      Schema.Tuple([Schema.Array(Schema.Tuple([Schema.String, Schema.Finite])), Schema.Finite]),
    )(JSON.parse(new TextDecoder().decode(bytes)))
    return new Page(new Map(values), total)
  },
  save: (state) =>
    new TextEncoder().encode(JSON.stringify([[...state.values].sort(([a], [b]) => (a < b ? -1 : 1)), state.total])),
  overlaps: (_s, a, b) => a === b,
  settle: (state) => {
    const after = [...state.values.values()].reduce((a, b) => a + b, 0)
    return { after, before: state.putTotal(after), count: 1 }
  },
  putResults: (state, results) => {
    state.putTotal(Schema.decodeUnknownSync(Schema.Finite)(results))
  },
})
export const start = (): Uint8Array =>
  new TextEncoder().encode(
    JSON.stringify([
      [
        ['a', 1],
        ['b', 2],
      ],
      3,
    ]),
  )
export const textOf = (state: Reader): string => new TextDecoder().decode(page.save(state))
export const settle = { now: '2026-12-19T00:00:00Z', fresh: 'no' } as const
