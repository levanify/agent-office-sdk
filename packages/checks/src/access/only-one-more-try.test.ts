import { expect, it } from 'vitest'
import { WorkerPool } from '@office/server'
import { workerEntry } from './bounded-worker.ts'

it('V11 tries a file that is too large only once more, and leaves the workers of others alone [cap:WORK-H1]', async () => {
  const pool = new WorkerPool({
      entry: workerEntry(),
      gives: { atStartup: false },
      report: (error) => {
        throw error
      },
      workers: 3,
      megabytes: 128,
      secondsToStart: 5,
      seconds: 5,
    }),
    ask = (name: string, tenant: string) => pool.run('countPages', { name, bytes: Uint8Array.of(42) }, [tenant]),
    tenants = ['a', 'b', 'c'],
    all = () => Promise.all(tenants.map((tenant) => ask('small', tenant)))
  try {
    const before = await all()
    expect(new Set(before).size).toBe(3)
    expect(await ask('large', 'd')).toEqual(expect.objectContaining({ refused: 'too_large' }))
    expect((await all()).filter((pid) => before.includes(pid))).toHaveLength(2)
  } finally {
    await pool.close()
  }
})
