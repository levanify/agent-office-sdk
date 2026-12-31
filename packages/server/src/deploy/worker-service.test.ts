import { Effect } from 'effect'
import { mkdtemp, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { expect, it } from 'vitest'
import { isRefusal } from '@office/core'
import { fileWorkers } from './start-server.ts'
import { workerService } from './worker-service.ts'

it('V11 transports a real workbook and reopens it without allowing a second worker in the same slot [cap:WORK-H1]', async () => {
  const root = await mkdtemp(join(tmpdir(), 'isolated-')),
    path = join(root, 'work')
  const slot = workerService(() => 0, 2_048),
    settings = { workers: 1, sockets: [path] }
  const open = () =>
    Effect.runSync(fileWorkers(new URL('../../../draw/fonts/', import.meta.url), () => undefined, settings))
  const first = open(),
    second = open()
  await new Promise<void>((done) => {
    slot.listen(path, done)
  })
  try {
    const now = '2026-12-19T00:00:00Z',
      type = 'spreadsheet',
      title = 'Budget'
    const result = await Effect.runPromise(first.run('begin', { type, from: { kind: 'empty', title }, now }, ['one']))
    if (isRefusal(result)) throw new Error(result.message)
    expect(result.snapshot).toBeInstanceOf(Uint8Array)
    expect(result.snapshot.length).toBeGreaterThan(0)
    const of = { name: 'sample', title, type, from: 1, revision: 1, snapshot: result.snapshot, changes: [] }
    expect(await Effect.runPromise(second.run('save', { of }, ['two']))).toMatchObject({ refused: 'again' })
    const bytes = await Effect.runPromise(first.run('save', { of }, ['one']))
    if (isRefusal(bytes)) throw new Error(bytes.message)
    expect(bytes).toEqual(result.snapshot)
    await Effect.runPromise(first.close())
    await expect
      .poll(
        async () => {
          const saved = await Effect.runPromise(second.run('save', { of: { ...of, snapshot: bytes } }, ['two']))
          return isRefusal(saved) ? saved.refused : saved
        },
        { timeout: 10_000 },
      )
      .toEqual(bytes)
  } finally {
    await Promise.all([Effect.runPromise(first.close()), Effect.runPromise(second.close())])
    await new Promise<void>((done) => {
      slot.close(() => {
        done()
      })
    })
    await rm(root, { recursive: true, force: true })
  }
}, 30_000)
it('V11 does not work with a calculation engine that the slot cannot read [cap:WORK-H1]', async () => {
  const root = await mkdtemp(join(tmpdir(), 'isolated-')),
    path = join(root, 'work'),
    slot = workerService(() => 0, 2_048, join(root, 'no-engine.wasm')),
    office = Effect.runSync(
      fileWorkers(new URL('../../../draw/fonts/', import.meta.url), () => undefined, {
        workers: 1,
        sockets: [path],
        secondsToStart: 5,
      }),
    )
  await new Promise<void>((done) => {
    slot.listen(path, done)
  })
  try {
    const given = {
      type: 'spreadsheet',
      from: { kind: 'empty', title: 'Budget' },
      now: '2026-12-19T00:00:00Z',
    } as const
    expect(isRefusal(await Effect.runPromise(office.run('begin', given, ['one'])))).toBe(true)
  } finally {
    await Effect.runPromise(office.close())
    await new Promise<void>((done) => {
      slot.close(() => {
        done()
      })
    })
    await rm(root, { recursive: true, force: true })
  }
}, 30_000)
