import type { Reply } from '@office/server'
import { expect } from 'vitest'
import { Schema } from 'effect'
import { giving } from '@office/core'

export const textEntry = giving({ place: Schema.String, kind: Schema.String, text: Schema.String })
const content = Schema.Array(textEntry)
export function judgeUpdatedLinks(reply: Reply): void {
  const items = Schema.decodeUnknownSync(content)(reply['text'])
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
