import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { firstOf, firstRuns, type First, type Firsts } from '../../factory/gate/first-failure.ts'
import { SmallRepository } from './small-repository.ts'

const said = (says: string): First => firstOf({ state: 'failed', says }).first
const file = (name: string, from: string, body: string): string => `import { expect, it } from 'vitest'\nimport { ${name} } from '${from}'\n\nit('N05 ${name} works', () => {\n  ${body}\n})\n`

describe('a new case before the work', () => {
  it('M09 tells a missing feature from broken surroundings and from a crash', () => {
    expect(said('AssertionError: expected 1 to be 2')).toBe('fails as it should')
    expect(["Error: Cannot find module './median.ts' imported from x", 'Error: Failed to resolve import "@office/whiteboard" from "x"', "SyntaxError: The requested module './a.ts' does not provide an export named 'median'", 'TypeError: median is not a function'].map(said)).toEqual(Array.from({ length: 4 }, () => 'not built yet'))
    expect(['Error: Failed to resolve import "zod" from "x"', 'Error: connect ECONNREFUSED 127.0.0.1:5432', 'Error: Test timed out in 5000ms.', "TypeError: Cannot read properties of undefined (reading 'a')", ''].map(said)).toEqual(Array.from({ length: 5 }, () => 'proves nothing'))
    expect(firstOf({ state: 'passed', says: '' }).first).toBe('passes already')
  })
  describe('in a copy of the code as it was', () => {
    let small: SmallRepository
    beforeAll(async () => { small = await SmallRepository.make() })
    afterAll(async () => { await small.remove() })
    const runs = (base: string, change: string): Promise<Firsts> => firstRuns({ repository: small.folder, base, change, allowed: {}, workers: 1 })

    it('M09 runs each new case without the work that comes with it, and leaves out the old ones', async () => {
      const change = await small.change({
        'packages/sheet/src/model/median.ts': 'export const median = (): number => 2\n', 'packages/sheet/src/model/median.test.ts': file('median', './median.ts', 'expect(median()).toBe(2)'),
        'packages/sheet/src/model/blanks.test.ts': file('average', './average.ts', 'expect(average([1, null, 3])).toBe(2)'), 'packages/sheet/src/model/plain.test.ts': file('average', './average.ts', 'expect(average([2])).toBe(2)'),
      })
      const { cases, control } = await runs('HEAD', change)
      expect(control).toBe('sound')
      expect(cases.map(({ name, first }) => `${/(\w+)\.test\.ts/.exec(name)?.[1] ?? ''}: ${first}`).sort()).toEqual(['blanks: fails as it should', 'median: not built yet', 'plain: passes already'])
    })
    it('M09 decides nothing when no case that was there passes either', async () => {
      const base = await small.change({ 'packages/sheet/src/model/cells.ts': 'export const filled = (): never => { throw new Error("broken") }\n', 'packages/sheet/src/model/average.ts': 'export const average = (): number => 0\n' })
      const change = await small.change({ 'packages/sheet/src/model/blanks.test.ts': file('average', './average.ts', 'expect(average([1, null, 3])).toBe(2)') })
      const { cases, control } = await runs(base, change)
      expect([cases, typeof control === 'string' ? control : control.broken]).toEqual([[], expect.stringContaining('largest.test.ts')])
    })
  })
})
