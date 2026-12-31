import { Effect } from 'effect'
import { mkdtemp, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { expect, it } from 'vitest'
import { isRefusal } from '@office/core'
import { fileWorkers } from './start-server.ts'
import { workerService } from './worker-service.ts'

it('V11 reaches the healthy isolated service on retry when the first service remains offline [cap:WORK-H1]', async () => {
  const root = await mkdtemp(join(tmpdir(), 'worker-retry-')),
    path = join(root, 'second')
  const slot = workerService(() => 0, 2_048)
  await new Promise<void>((done) => {
    slot.listen(path, done)
  })
  const pool = Effect.runSync(
    fileWorkers(new URL('../../../draw/fonts/', import.meta.url), () => undefined, {
      workers: 2,
      sockets: [join(root, 'first'), path],
    }),
  )
  try {
    const run = (tenant: string) =>
      Effect.runPromise(
        pool.run(
          'begin',
          { type: 'spreadsheet', from: { kind: 'empty', title: 'Budget' }, now: '2026-12-19T00:00:00Z' },
          [tenant],
        ),
      )
    expect(await run('a')).toMatchObject({ refused: 'again' })
    const next = await run('b')
    expect(isRefusal(next) ? next.refused : 'made').toBe('made')
  } finally {
    await Effect.runPromise(pool.close())
    await new Promise<void>((done) => {
      slot.close(() => {
        done()
      })
    })
    await rm(root, { recursive: true, force: true })
  }
})
