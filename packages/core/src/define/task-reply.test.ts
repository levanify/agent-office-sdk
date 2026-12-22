import { it, expect } from 'vitest'
import { inspectedObjects } from './fields.ts'

it('T13 validates completion and labels without rejecting older replies or future task fields [cap:DO-13]', () => {
  const paragraph = { id: 'k_123', place: 'paragraph 1', kind: 'paragraph', text: 'Review' }
  const checked = { checked: true, label: 'Review', future: 'display' }
  expect(inspectedObjects.parse([paragraph])).toEqual([paragraph])
  expect(inspectedObjects.parse([{ ...paragraph, task: checked }])).toEqual([{ ...paragraph, task: checked }])
  for (const task of [
    { checked: 'true', label: 'Review' },
    { checked: false, label: 3 },
    { checked: false },
    { label: 'Review' },
    null,
  ]) {
    expect(inspectedObjects.safeParse([{ ...paragraph, task }]).success).toBe(false)
  }
})
