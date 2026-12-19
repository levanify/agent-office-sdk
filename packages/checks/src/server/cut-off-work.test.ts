import { readdir } from 'node:fs/promises'
import { afterAll, beforeAll, expect, it } from 'vitest'
import { makeBackup } from '@office/server'
import { makePlace, type Place } from './test-office.ts'

let place: Place
beforeAll(async () => { place = await makePlace() }, 120_000)
afterAll(async () => { await place.drop() })
it('V10 a backup says that it failed when the database ends its connection, and the program goes on', async () => {
  const unheard: unknown[] = [], hears = (error: unknown): void => { unheard.push(error) }, to = `${place.folder}/backup`
  process.on('uncaughtExceptionMonitor', hears)
  try {
    const backup = Promise.allSettled([makeBackup({ owner: place.database.owner, files: place.folder, to, tools: { program: 'sh', first: ['-c', 'sleep 2; exit 3'] } })])
    await expect.poll(() => place.database.ask("select pg_terminate_backend(pid) as ended from pg_stat_activity where datname = current_database() and state = 'idle in transaction' and query like 'select path from snapshot%'"), { timeout: 10_000 }).toEqual([{ ended: true }])
    expect([(await backup).map((its) => its.status), unheard.map(String), (await readdir(place.folder)).includes('backup')]).toEqual([['rejected'], [], false])
  } finally { process.off('uncaughtExceptionMonitor', hears) }
}, 60_000)
