import { expect, it } from 'vitest'
import { WorkerPool } from '@office/server'
import { workerEntry } from './bounded-worker.ts'

it('T14 does not refuse a file because of the memory that the file before it used [cap:WORK-H1]', async () => {
  const pool = new WorkerPool({
    entry: workerEntry(),
    gives: { atStartup: false },
    report: (error) => {
      throw error
    },
    workers: 1,
    megabytes: 170,
    secondsToStart: 5,
    seconds: 5,
  })
  const ask = (tenant: string) => pool.run('countPages', { name: 'keeps', bytes: Uint8Array.of(42) }, [tenant])
  try {
    const first = await ask('a')
    expect(first).toBeGreaterThan(0)
    const second = await ask('b')
    expect(second).toBeGreaterThan(0)
    expect(second).not.toBe(first)
  } finally {
    await pool.close()
  }
})
