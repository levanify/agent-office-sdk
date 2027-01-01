import { Result, Schema } from 'effect'
import { it, expect } from 'vitest'
import { readAs } from './read-as.ts'
import { inspectedObjects } from './content-fields.ts'

it('T13 checks optional section line rules on inspected paragraphs and permits future fields [cap:DO-25]', () => {
  const item = { id: 'k_123', place: 'paragraph 1', kind: 'paragraph', text: 'Review' }
  const rule = { step: 2, start: 7, restart: 'section', suppressed: true, future: 5 }
  expect(Schema.decodeUnknownSync(inspectedObjects)([item])).toEqual([item])
  const entry = { ...item, lineNumbers: rule }
  expect(Schema.decodeUnknownSync(inspectedObjects)([entry])).toEqual([entry])
  expect(Result.isSuccess(readAs(inspectedObjects, [{ ...item, lineNumbers: { ...rule, restart: 'chapter' } }]))).toBe(
    true,
  )
  for (const invalid of [{ step: 0 }, { start: -2 }, { restart: 5 }, { step: 2.5 }, { suppressed: 'yes' }]) {
    expect(Result.isSuccess(readAs(inspectedObjects, [{ ...item, lineNumbers: { ...rule, ...invalid } }]))).toBe(false)
  }
})
