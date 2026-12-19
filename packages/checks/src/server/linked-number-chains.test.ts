import { describe, expect, it } from 'vitest'
import { playChain } from '../long-runs/frame.ts'
import { serverRuns } from '../long-runs/server-runs.ts'

const seeds = (process.env['LINK_SEEDS'] ?? '1,2').split(',').map(Number), length = Number(process.env['LINK_STEPS'] ?? 12)
describe('twenty linked numbers while people and an agent rearrange their model', () => {
  it('L02 never shows the number of another row, in a deck, a document and a second model', async () => {
    const run = serverRuns['server-links'], opened = await run.opens(), wrong: string[] = [], counts: Record<string, number> = {}
    for (const seed of seeds) {
      const ran = await playChain(run, opened, { seed, length })
      if (ran.wrong !== undefined) wrong.push(`seed ${seed}, step ${ran.steps.length}: ${ran.wrong}`)
      for (const [what, n] of Object.entries(ran.counts ?? {})) counts[what] = (counts[what] ?? 0) + n
    }
    await opened.close?.()
    expect(wrong).toEqual([])
    expect(counts['right after an update']).toBeGreaterThan(20)
  }, 1_200_000)
})
