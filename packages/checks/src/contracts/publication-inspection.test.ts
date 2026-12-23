import { actions } from '@office/core'
import { expect, it } from 'vitest'
it('W01 T12 validates cited publication keys and records on object reads as well as content [cap:DO-49] [cap:CMD-DOCUMENT-SET-BIBLIOGRAPHY-SOURCE]', () => {
  const p = { id: 'p', place: 'paragraph 1', text: 'Sales. [report]', kind: 'paragraph' }
  const entry = { key: 'report', author: 'K. Lee', year: 2026, title: 'Results', style: 'key' }
  const { objects, text } = actions.fetch.reply.shape
  for (const schema of [text, objects]) {
    const valid = [
      { ...p, citations: ['report'] },
      { ...p, id: 'p3', place: 'paragraph 3', text: '[report] K. Lee (2026). Results', publications: [entry] },
    ]
    expect(schema.parse(valid)).toEqual(valid)
    expect(schema.safeParse([{ ...p, citations: ['bad key'] }]).success).toBe(false)
    expect(schema.safeParse([{ ...p, publications: [{ ...entry, year: -1 }] }]).success).toBe(false)
    expect(
      schema.safeParse([{ ...p, publications: [{ key: 'report', legacy: true, title: 'Guessed' }] }]).success,
    ).toBe(false)
  }
})
