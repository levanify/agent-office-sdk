import { Result, Schema } from 'effect'
import { readAs, actions } from '@office/core'
import { expect, it } from 'vitest'
it('W01 T12 validates cited publication keys and records on object reads as well as content [cap:DO-49] [cap:CMD-DOCUMENT-SET-BIBLIOGRAPHY-SOURCE]', () => {
  const p = { id: 'p', place: 'paragraph 1', text: 'Sales. [report]', kind: 'paragraph' }
  const entry = { key: 'report', author: 'K. Lee', year: 2026, title: 'Results', style: 'key' }
  const { objects, text } = actions.fetch.reply.schema.fields
  for (const schema of [text, objects]) {
    const valid = [
      { ...p, citations: ['report'] },
      { ...p, id: 'p3', place: 'paragraph 3', text: '[report] K. Lee (2026). Results', publications: [entry] },
    ]
    expect(Schema.decodeUnknownSync(schema)(valid)).toEqual(valid)
    expect(Result.isSuccess(readAs(schema, [{ ...p, citations: ['bad key'] }]))).toBe(false)
    expect(Result.isSuccess(readAs(schema, [{ ...p, publications: [{ ...entry, year: -1 }] }]))).toBe(false)
    expect(
      Result.isSuccess(readAs(schema, [{ ...p, publications: [{ key: 'report', legacy: true, title: 'Guessed' }] }])),
    ).toBe(false)
  }
})
