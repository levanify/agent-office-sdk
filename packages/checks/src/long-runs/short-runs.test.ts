import { describe, expect, it } from 'vitest'
import { docRuns } from './doc-runs.ts'
import { deckRuns } from './deck-runs.ts'
import { playChain, type LongRun } from './frame.ts'
import { sheetRuns } from './sheet-runs.ts'

const played = async (run: LongRun, seeds: readonly number[], length: number): Promise<{ readonly wrong: readonly string[]; readonly counts: Readonly<Record<string, number>> }> => {
  const opened = await run.opens(), wrong: string[] = [], counts: Record<string, number> = {}
  for (const seed of seeds) {
    const ran = await playChain(run, opened, { seed, length })
    if (ran.wrong !== undefined) wrong.push(`seed ${seed}: ${ran.wrong}`)
    for (const [what, n] of Object.entries(ran.counts ?? {})) counts[what] = (counts[what] ?? 0) + n
  }
  await opened.close?.()
  return { wrong, counts }
}

describe('short pieces of the long runs, always the same ones', () => {
  it('A10 takes every change of a long chain back, with each saved file checked', async () => {
    const { wrong, counts } = await played(sheetRuns['sheet-undo'], [1, 2], 50)
    expect(wrong).toEqual([])
    expect(counts['made']).toBeGreaterThan(40)
  }, 300_000)
  it('F02 saves and checks the file after each change to rows, columns, tables and merges', async () => {
    expect((await played(sheetRuns['sheet-structure'], [1, 2, 3], 15)).wrong).toEqual([])
  }, 300_000)
  it('F02 does the same with workbooks that Excel made', async () => {
    expect((await played(sheetRuns['sheet-office'], [1, 2, 3], 8)).wrong).toEqual([])
  }, 300_000)
  it('E03 brings two people to one workbook who change it at the same moment', async () => {
    expect((await played(sheetRuns['sheet-two'], [1, 2, 3], 15)).wrong).toEqual([])
  }, 300_000)
  it('D06 edits, saves and opens decks that PowerPoint made', async () => {
    expect((await played(deckRuns['deck-office'], [1, 2, 3], 8)).wrong).toEqual([])
  }, 300_000)
  it('W01 edits, saves and opens documents that Word made', async () => {
    expect((await played(docRuns['doc-office'], [1, 2, 3], 8)).wrong).toEqual([])
  }, 300_000)
})
