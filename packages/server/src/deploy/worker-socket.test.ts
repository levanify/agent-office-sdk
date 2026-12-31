import { Effect } from 'effect'
import { mkdtemp, rm } from 'node:fs/promises'
import { createServer } from 'node:net'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { serialize } from 'node:v8'
import { expect, it } from 'vitest'
import { isRefusal } from '@office/core'
import { fileWorkers } from './start-server.ts'

it('V11 refuses incomplete, out-of-order or oversized worker frames and recovers on the next connection [cap:WORK-H1]', async () => {
  const root = await mkdtemp(join(tmpdir(), 'worker-reply-')),
    path = join(root, 'work')
  const settings = { workers: 1, sockets: [path], secondsToStart: 3, seconds: 3 }
  const pool = Effect.runSync(fileWorkers(new URL('../../../draw/fonts/', import.meta.url), () => undefined, settings))
  let connected = 0
  const server = createServer((socket) => {
    socket.on('error', () => socket.destroy())
    connected++
    const reply = (value: object): void => {
      const body = serialize(value),
        size = Buffer.alloc(4)
      size.writeUInt32BE(body.length)
      socket.write(size.subarray(0, 1))
      socket.write(size.subarray(1))
      socket.write(body)
    }
    if (connected === 1) socket.end(Buffer.from([0, 1]))
    else if (connected === 2) reply({ kind: 'made', reports: [], made: 7 })
    else if (connected === 3) socket.end(Buffer.from([255, 255, 255, 255]))
    else {
      reply({ kind: 'ready' })
      socket.once('data', () => reply({ kind: 'made', reports: [], made: 3 }))
    }
  })
  await new Promise<void>((resolve) => {
    server.listen(path, resolve)
  })
  try {
    const ask = () =>
      Effect.runPromise(pool.run('countPages', { name: 'sample.pdf', bytes: Uint8Array.of(1, 2) }, ['one']))
    for (let i = 0; i < 3; i++) {
      const result = await ask()
      expect(isRefusal(result) ? result.refused : 'ran').toBe('again')
    }
    expect(await ask()).toBe(3)
    expect(connected).toBe(4)
  } finally {
    await Effect.runPromise(pool.close())
    await new Promise<void>((done) => {
      server.close(() => {
        done()
      })
    })
    await rm(root, { recursive: true, force: true })
  }
}, 30_000)
