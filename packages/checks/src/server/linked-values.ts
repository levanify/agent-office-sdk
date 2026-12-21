import type { Reply } from '@office/server'
import { expect } from 'vitest'
export function judgeUpdatedLinks(reply: Reply): void {
  const said = JSON.stringify(reply)
  expect(said.match(/777/g)?.length).toBeGreaterThanOrEqual(2)
  expect(said).not.toContain('320')
}
