import { expect, it } from 'vitest'
import { WorkerPool } from '@office/server'
import { workerEntry } from './bounded-worker.ts'

const poolFor = (atStartup: boolean, megabytes = 64, workers = 1): WorkerPool =>
  new WorkerPool({
    entry: workerEntry(),
    gives: { atStartup },
    report: (error) => {
      throw error
    },
    workers,
    megabytes,
    secondsToStart: 5,
    seconds: 5,
  })
const ask = (pool: WorkerPool, name: string, tenant: string) =>
  pool.run('countPages', { name, bytes: Uint8Array.of(42) }, [tenant])

it('V11 reuses an isolated process without passing the server environment to the file worker [cap:WORK-H1]', async () => {
  const pool = poolFor(false)
  const prior = process.env['OFFICE_PRIVATE_PROBE']
  try {
    process.env['OFFICE_PRIVATE_PROBE'] = 'private'
    const pid = await ask(pool, 'small', 'a')
    expect(pid).not.toEqual(process.pid)
    expect(pid).toBeGreaterThan(0)
    expect(await ask(pool, 'small', 'a')).toBe(pid)
  } finally {
    if (prior === undefined) delete process.env['OFFICE_PRIVATE_PROBE']
    else process.env['OFFICE_PRIVATE_PROBE'] = prior
    await pool.close()
  }
})

it('T14 refuses a transient external allocation before accepting its reply and serves the next tenant [cap:WORK-H1]', async () => {
  const pool = poolFor(false)
  try {
    expect(await ask(pool, 'large', 'a')).toEqual(expect.objectContaining({ refused: 'too_large' }))
    expect(await ask(pool, 'small', 'b')).toBeGreaterThan(0)
  } finally {
    await pool.close()
  }
})

it('T14 does not refuse a file because of the memory that the file before it used [cap:WORK-H1]', async () => {
  const pool = poolFor(false, 170)
  try {
    const first = await ask(pool, 'keeps', 'a')
    expect(first).toBeGreaterThan(0)
    const second = await ask(pool, 'keeps', 'b')
    expect(second).toBeGreaterThan(0)
    expect(second).not.toBe(first)
  } finally {
    await pool.close()
  }
})

it('V11 tries a file that is too large only once more, and leaves the workers of others alone [cap:WORK-H1]', async () => {
  const pool = poolFor(false, 64, 3),
    tenants = ['a', 'b', 'c'],
    all = () => Promise.all(tenants.map((tenant) => ask(pool, 'small', tenant)))
  try {
    const before = await all()
    expect(new Set(before).size).toBe(3)
    expect(await ask(pool, 'large', 'd')).toEqual(expect.objectContaining({ refused: 'too_large' }))
    expect((await all()).filter((pid) => before.includes(pid))).toHaveLength(2)
  } finally {
    await pool.close()
  }
})

it('V11 refuses a startup allocation that already exceeds the memory budget [cap:WORK-H1]', async () => {
  const pool = poolFor(true)
  try {
    expect(await ask(pool, 'small', 'a')).toEqual(expect.objectContaining({ refused: 'too_large' }))
  } finally {
    await pool.close()
  }
})
