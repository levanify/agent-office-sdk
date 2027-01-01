import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { taking } from '@office/core'
import { takesInWords } from './takes-in-words.ts'

it('T20 keeps compact names scoped to types and preserves bounds, quoted values and descriptions [cap:ROUTE-FETCH]', () => {
  const fields = taking({
    T: Schema.String,
    N: Schema.Finite,
    I: Schema.Int.check(Schema.isGreaterThanOrEqualTo(3), Schema.isLessThanOrEqualTo(37)),
    B: Schema.Boolean,
    literal: Schema.Literals(['T', 'N', 'text', 'number']),
    items: Schema.Array(Schema.String.annotate({ description: 'N and T are literal field names' })),
  })
  const list = Array.from({ length: 48 }, (_, i) => ({
    name: 'entry' + i,
    takes: taking({
      ['point' + i]: fields.fields.N,
      ['flag' + i]: fields.fields.B,
      ['index' + i]: fields.fields.I,
      ['label' + i]: fields.fields.T,
      ...fields.fields,
    }),
  }))
  const reply = takesInWords(list)
  expect(Object.values(reply.shared)).toContain('number')
  expect(Object.values(reply.shared)).toContain('text')
  const first = reply.takes.get('entry0')
  expect(first).toContain('T:')
  expect(first).toContain('N:')
  expect(first).toContain('I:')
  expect(first).toContain('B:')
  const text = JSON.stringify([first, reply.shared])
  expect(text).toContain("'T'|'N'|'text'|'number'")
  expect(text).toContain('N and T are literal field names')
  expect(text).toContain('3..37')
  expect(takesInWords(list)).toEqual(reply)
  const one = takesInWords(list.slice(0, 1))
  expect(one.takes.get('entry0')).toContain('point0: number')
  expect(one.takes.get('entry0')).toContain('label0: string')
  expect(one.takes.get('entry0')).toContain('index0: whole number 3..37')
})
