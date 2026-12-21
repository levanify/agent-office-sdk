import type { Reply } from '@office/server'
import { expect } from 'vitest'
import { z } from 'zod'

export const textEntry = z.looseObject({ place: z.string(), kind: z.string(), text: z.string() })
const content = z.array(textEntry)
export function judgeUpdatedLinks(reply: Reply): void {
  const items = content.parse(reply['text'])
  const chart = items.filter((item) => item.kind === 'chart')
  expect(chart).toHaveLength(1)
  expect(chart[0]?.text.split('\n')).toContain('2025 | 777')
  const statement = items.filter((item) => item.place === 'Slide 1/Title 1' || item.place === 'paragraph 2')
  expect(statement).toHaveLength(1)
  expect(statement[0]?.text).toBe(
    statement[0]?.place === 'paragraph 2' ? 'Revenue grew 777 this year.' : 'Revenue grew 777',
  )
  for (const item of items) expect(item.text).not.toContain('320')
}
