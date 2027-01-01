import { mkdtemp, readFile, rm } from 'node:fs/promises'
import { createServer, type Server } from 'node:net'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { expect, it } from 'vitest'
import { Effect, Schema } from 'effect'
import { isRefusal } from '@office/core'
import { fileWorkers } from './start-server.ts'
import { receive, send } from './worker-channel.ts'

interface Slot {
  readonly server: Server
  readonly heavy: () => readonly string[]
  readonly connected: () => number
}
function slotThatRunsOutOfMemory(): Slot {
  let heavy: readonly string[] = [],
    connected = 0
  const server = createServer((socket) => {
    connected++
    socket.on('error', () => socket.destroy())
    receive(socket, (value) => {
      const { name } = Schema.decodeUnknownSync(Schema.Struct({ takes: Schema.Struct({ name: Schema.String }) }))(
        value,
      ).takes
      if (!name.startsWith('heavy')) {
        send(socket, { kind: 'made', reports: [], made: 3 })
        return
      }
      heavy = [...heavy, name]
      send(socket, { kind: 'memory' })
    })
    send(socket, { kind: 'ready' })
  })
  return { server, heavy: () => heavy, connected: () => connected }
}
async function withTwoSlots(
  check: (
    ask: (name: string, tenant: string) => Promise<string | number | null>,
    slots: readonly Slot[],
  ) => Promise<void>,
): Promise<void> {
  const root = await mkdtemp(join(tmpdir(), 'second-try-')),
    slots = [slotThatRunsOutOfMemory(), slotThatRunsOutOfMemory()],
    sockets = slots.map((_, i) => join(root, String(i)))
  for (const [i, { server }] of slots.entries())
    await new Promise<void>((done) => {
      server.listen(sockets[i], done)
    })
  const pool = Effect.runSync(
    fileWorkers(new URL('../../../draw/fonts/', import.meta.url), () => undefined, { workers: 2, sockets }),
  )
  try {
    await check(async (name, tenant) => {
      const answer = await Effect.runPromise(
        pool.run('countPages', { name, bytes: Uint8Array.of(1) }, [tenant, tenant]),
      )
      return isRefusal(answer) ? answer.refused : answer
    }, slots)
  } finally {
    await Effect.runPromise(pool.close())
    await Promise.all(
      slots.map(
        ({ server }) =>
          new Promise<void>((done) =>
            server.close(() => {
              done()
            }),
          ),
      ),
    )
    await rm(root, { recursive: true, force: true })
  }
}
const breathe = (): Promise<void> => readFile(import.meta.filename).then(() => undefined)
const triesOf = (slots: readonly Slot[], name: string): number =>
  slots.flatMap(({ heavy }) => heavy()).filter((one) => one === name).length

it('V11 gives a heavy file one more try on the socket that is free, and leaves the idle worker alone [cap:WORK-H1]', async () => {
  await withTwoSlots(async (ask, slots) => {
    expect(await Promise.all([ask('small', 'a'), ask('small', 'b')])).toEqual([3, 3])
    expect(await ask('heavy-one', 'c')).toBe('too_large')
    expect(triesOf(slots, 'heavy-one')).toBe(2)
    expect(await Promise.all([ask('small', 'a'), ask('small', 'b')])).toEqual([3, 3])
    expect(slots.map(({ connected }) => connected()).toSorted((a, b) => a - b)).toEqual([1, 3])
  })
}, 60_000)

it('V11 answers two people with heavy files after at most two tries each, while others go on working [cap:WORK-H1]', async () => {
  await withTwoSlots(async (ask, slots) => {
    const names = ['heavy-a', 'heavy-b', 'heavy-c', 'heavy-d'],
      line = { isEmpty: false }
    const sending = Promise.all(names.map((name, i) => ask(name, i % 2 === 0 ? 'one' : 'two'))).finally(() => {
      line.isEmpty = true
    })
    let served = 0
    while (!line.isEmpty) {
      expect(await ask('small', 'x')).toBe(3)
      served++
      await breathe()
    }
    expect(await sending).toEqual(names.map(() => 'too_large'))
    expect(served).toBeGreaterThan(0)
    for (const name of names) expect(triesOf(slots, name)).toBeLessThanOrEqual(2)
  })
}, 60_000)
