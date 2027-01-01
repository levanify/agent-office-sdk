import { inspect } from 'node:util'
import { Effect, Schema } from 'effect'
import { describe, expect, it } from 'vitest'
import { UserText } from './ids.ts'
import { otherForm, ownData } from './own-data.ts'
import { orTooMuch } from './too-much.ts'

const Row = Schema.Struct({ text: UserText, height: Schema.Finite })
const readRow = ownData(Row)
const long = 'a'.repeat(10_000_001)

describe('values of our own that have another form', () => {
  it('N05 gives back what has the right form, without what the form does not know [cap:WORK-K1]', () => {
    expect(readRow({ text: 'Rent', height: 12, seen: true })).toEqual({ text: 'Rent', height: 12 })
  })
  it('N05 answers an edit with too long a text in the same way, however the text was read [cap:WORK-K1]', () => {
    for (const read of [
      () => UserText.make(long),
      () => readRow({ text: long, height: 12 }),
      () => Schema.decodeUnknownSync(Row)({ text: long, height: 12 }),
    ])
      expect(orTooMuch<unknown>(read)).toHaveProperty('refused', 'invalid')
  })
  it('N05 stops at a value of another kind, because that is a mistake of ours [cap:WORK-K1]', () => {
    expect(() => orTooMuch(() => readRow({ text: 'Rent' }))).toThrow(Error)
    expect(() => orTooMuch(() => readRow({ text: long, height: 'high' }))).toThrow(Error)
    expect(otherForm(new Error('The disk is full', { cause: new Error('No space') }))).toBeUndefined()
  })
  it.each(['{"text":"Rent","height":"SECRET"}', '{"text":SECRET}'])(
    'V11 names the field and never the value, also when a host logs the whole error, for %s [cap:WORK-K1]',
    (stored) => {
      const read = Effect.try({ try: () => ownData(Schema.fromJsonString(Row))(stored), catch: (error) => error }),
        logged = inspect(Effect.runSync(Effect.flip(read)), { depth: 9 })
      expect(logged).toContain('Our own data has another form')
      expect(logged).not.toContain('SECRET')
    },
  )
})
