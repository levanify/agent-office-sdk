import { expect, it } from 'vitest'
import { WorkerPool } from '@office/server'
import { workerEntry } from './bounded-worker.ts'

it('T14 opens a small file in a server that itself once used more memory than one file may use [cap:WORK-H1]', async () => {
  const megabytes = 250,
    used = Buffer.alloc(2 * megabytes * 1024 * 1024, 1)
  expect(process.memoryUsage.rss()).toBeGreaterThan(megabytes * 1024 * 1024)
  const pool = new WorkerPool({
    entry: workerEntry(),
    gives: { atStartup: false },
    report: (error) => {
      throw error
    },
    workers: 1,
    megabytes,
    secondsToStart: 5,
    seconds: 5,
  })
  try {
    expect(await pool.run('countPages', { name: 'small', bytes: Uint8Array.of(42) }, ['a'])).toBeGreaterThan(0)
    expect(used.at(-1)).toBe(1)
  } finally {
    await pool.close()
  }
})
