import { beforeAll, describe, expect, it } from 'vitest'
import { levels } from './advice.ts'
import { contractWith } from './changed-contract.ts'
import { breaking, harmless } from './planned-changes.ts'
import { compare, inWords } from './compare.ts'
import { contractNow } from './contract-now.ts'
import { exampleProblems } from './old-examples.ts'
import { roomToGrow } from './room-to-grow.ts'
import type { SavedContract } from './saved-contract.ts'

describe('what a change to our contract does to those who use it', () => {
  let saved: SavedContract
  beforeAll(async () => { saved = await contractNow() }, 600_000)
  it('C09 covers every action, edit, live message, recorded step, address and component', () => {
    expect(Object.keys(saved.actions).sort()).toEqual(['search', 'fetch', 'download', 'open', 'upload', 'create', 'edit', 'undo', 'restore', 'merge', 'share', 'delete', 'decide', 'session'].sort())
    expect(Object.values(saved.edits).flat().length).toBeGreaterThanOrEqual(165)
    expect(Object.values(saved.recorded).flatMap(Object.keys).length).toBeGreaterThan(165)
    expect(saved.addresses.length).toBeGreaterThan(20)
    expect(Object.keys(saved.components)).toContain('public.d.ts')
    expect(compare(saved, structuredClone(saved))).toEqual([])
    expect(exampleProblems(saved)).toEqual([])
  })
  it('C09 leaves room to grow, so that nothing has to break later', () => { expect(roomToGrow(saved)).toEqual([]) })
  it.each([...breaking, ...harmless].map((p) => [p.gap ?? 'C09', p.what, p] as const))('%s %s', (_number, _what, { steps, expects, says }) => {
    const found = compare(saved, contractWith(saved, steps)), worst = levels.find((level) => found.some((c) => c.level === level)) ?? 'nothing'
    expect([worst, found.map(inWords)]).toEqual([expects, says === undefined ? expect.anything() : expect.arrayContaining([expect.stringContaining(says)])])
  }, 600_000)
})
