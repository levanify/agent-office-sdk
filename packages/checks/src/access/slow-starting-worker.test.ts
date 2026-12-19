import { afterEach, describe, expect, it } from 'vitest'
import { isRefusal } from '@office/core'
import { WorkerPool } from '@office/server'

describe('a server so busy that a new worker starts slowly', () => {
  const pools: WorkerPool[] = [], told: unknown[] = []
  const poolThatWaits = (wait: number, secondsToStart: number): WorkerPool => { const pool = new WorkerPool({ entry: new URL('./slow-starting-worker.ts', import.meta.url), gives: { wait }, report: (error) => { told.push(error) }, workers: 1, secondsToStart }); pools.push(pool); return pool }
  afterEach(async () => { await Promise.all(pools.splice(0).map((p) => p.close())); told.length = 0 })
  const counts = (pool: WorkerPool): Promise<unknown> => pool.run('countPages', { bytes: new Uint8Array(), name: 'a.txt' }, ['o_one'])
  it('V11 asks to try again, never blames the file, and goes on with the worker that it was waiting for', async () => {
    const pool = poolThatWaits(6_000, 5)
    expect(await counts(pool)).toMatchObject({ refused: 'again' })
    expect(told).toHaveLength(1)
    let answer = await counts(pool)
    for (let tries = 0; tries < 8 && isRefusal(answer) && answer.refused === 'again'; tries++) answer = await counts(pool)
    expect(answer).toMatchObject({ refused: 'unsupported' })
  }, 120_000)
})
