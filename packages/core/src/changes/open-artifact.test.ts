import { describe, expect, it } from 'vitest'
import { z } from 'zod'
import { defineEdit, defineInverse, undoWith, type Context, type Inverse } from '../define/edit.ts'
import { Amount, lastingText, record, UserText } from '../define/ids.ts'
import { placeFrom } from '../define/place.ts'
import { defineType } from '../define/type.ts'
import { OpenArtifact } from './open-artifact.ts'

interface Reader { readonly lines: readonly string[]; readonly total: number }
class Lines implements Reader {
  readonly #lines: string[]
  #total = 0
  constructor(lines: readonly string[]) { this.#lines = [...lines] }
  get lines(): readonly string[] { return this.#lines }
  get total(): number { return this.#total }
  readonly add = (line: string): void => { this.#lines.push(line) }
  readonly drop = (): void => { this.#lines.pop() }
  readonly count = (total: number): void => { this.#total = total }
}
const Short = lastingText('Short', 10), Stored = record({ line: UserText })
const drop: Inverse<Reader, Lines, 'drop', z.infer<typeof Stored>> = defineInverse<Reader, Lines>()({ name: 'drop', version: 1, stored: Stored, refuses: [], check: () => undefined, touches: () => [{ writes: placeFrom('end'), what: 'content' }], apply: (state, e) => { state.drop(); return undoWith(drop, e) } })
const add = defineEdit<Reader, Lines>()({
  name: 'add', version: 1, role: 'editor', says: 'Adds a line', input: z.strictObject({ line: z.string() }), stored: Stored, refuses: [], check: () => undefined, touches: () => [{ writes: placeFrom('end'), what: 'content' }], example: { line: 'a' },
  resolve: (state, { line }) => {
    if (line === 'breaks') throw new RangeError(`There are ${state.lines.length}`)
    return { line: UserText.parse(Short.parse(line)) }
  },
  apply: (state, e) => {
    if (e.line === 'fails') throw new RangeError('Not written')
    state.add(e.line)
    return undoWith(drop, e)
  },
})
const type = defineType<Reader, Lines>()({
  name: 'lines', edits: [add], inverses: [drop], empty: () => new Uint8Array(), open: (bytes) => new Lines(z.array(z.string()).parse(JSON.parse(new TextDecoder().decode(bytes)))), save: ({ lines }) => new TextEncoder().encode(JSON.stringify(lines)),
  overlaps: (_s, a, b) => a === b, putResults: (state, results) => { state.count(Amount.parse(results)) },
  settle: (state) => { if (state.lines.includes('uncounted')) throw new RangeError('Not counted'); state.count(state.lines.length); return undefined },
})
const context: Context = { ids: { next: () => 'x' }, author: 'ana', now: '2026-12-19T00:00:00Z', linked: () => undefined, upload: () => undefined }
const opened = () => new OpenArtifact(type, new TextEncoder().encode('["first"]')), settling = { now: context.now, fresh: 'no' } as const
const adding = (...lines: readonly string[]) => lines.map((line) => ({ edit: 'add', line }))

describe('a request with several edits', () => {
  it.each(['breaks', 'fails', 'uncounted'])('E01 does nothing at all when one of its edits stops with a fault: %s', (bad) => {
    const file = opened()
    expect(() => file.request(adding('second', 'third', bad), context, settling)).toThrow(RangeError)
    expect(file.reader.lines).toEqual(['first'])
  })
  it('E01 does the same for edits that somebody else has prepared', () => {
    const file = opened(), recorded = (line: string) => ({ edit: 'add', version: 1, recorded: { line } })
    expect(() => file.accept([recorded('second'), recorded('fails')], settling)).toThrow(RangeError)
    expect(file.reader.lines).toEqual(['first'])
  })
  it('E01 refuses what is too large for one edit, before anything is written', () => {
    const file = opened(), refused = file.request(adding('second', 'a line of twenty signs'), context, settling)
    expect('refusal' in refused ? [refused.refusal.refused, refused.index] : 'done').toEqual(['invalid', 1])
    expect(file.reader.lines).toEqual(['first'])
  })
})
