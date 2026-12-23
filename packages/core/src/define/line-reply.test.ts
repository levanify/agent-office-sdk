import { it, expect } from 'vitest'
import { inspectedObjects } from './fields.ts'

it('T13 checks optional section line rules on inspected paragraphs and permits future fields [cap:DO-25]', () => {
  const item = { id: 'k_123', place: 'paragraph 1', kind: 'paragraph', text: 'Review' }
  const rule = { step: 2, start: 7, restart: 'section', suppressed: true, future: 5 }
  expect(inspectedObjects.parse([item])).toEqual([item])
  const entry = { ...item, lineNumbers: rule }
  expect(inspectedObjects.parse([entry])).toEqual([entry])
  expect(inspectedObjects.safeParse([{ ...item, lineNumbers: { ...rule, restart: 'chapter' } }]).success).toBe(true)
  for (const invalid of [{ step: 0 }, { start: -2 }, { restart: 5 }, { step: 2.5 }, { suppressed: 'yes' }]) {
    expect(inspectedObjects.safeParse([{ ...item, lineNumbers: { ...rule, ...invalid } }]).success).toBe(false)
  }
})
