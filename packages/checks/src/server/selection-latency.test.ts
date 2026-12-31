import { Schema } from 'effect'
import { FromServer } from '@office/core'
import { expect, it } from 'vitest'
import { openFiles, sheetWith } from './changed-in-office.ts'
import { overTheWire } from './live-person.ts'
import { agentOf, idIn, numberIn } from './test-office.ts'

function observer(origin: string) {
  const welcome = Promise.withResolvers<string>()
  let next = Promise.withResolvers<string>()
  const socket = overTheWire(origin.replace('http', 'ws') + '/live', (text) => {
    const message = Schema.decodeUnknownSync(FromServer)(JSON.parse(text))
    if (message.kind === 'welcome') welcome.resolve(message.connection)
    if (message.kind === 'people' && message.people.length === 51) {
      const place = message.people.find((p) => p.place !== undefined)?.place
      if (place === undefined) next.reject(new Error('The moving selection disappeared'))
      else next.resolve(place)
    }
  })
  return {
    async enter(id: string, ticket: string) {
      socket.send(JSON.stringify({ kind: 'hello', id, ticket, revision: 1 }))
      return welcome.promise
    },
    prepare() {
      next = Promise.withResolvers<string>()
      return next.promise
    },
    close: socket.leave,
  }
}
it('E01 E09 sends each of 100 live selection moves to all 50 connected clients [cap:SH-63] [cap:ACTION-SESSION]', async () => {
  const files = await openFiles()
  const watchers: ReturnType<typeof observer>[] = []
  try {
    const { boss, mia, office, origin, acme } = files
    const id = await sheetWith(boss, 'Shared review', [[1, 2]], acme.shared)
    const connections = new Set<string>()
    for (let i = 0; i < 50; i++) {
      const peer = observer(origin)
      watchers.push(peer)
      connections.add(await peer.enter(id, await office.rooms.tickets.keep(i % 2 === 0 ? boss.key : mia.key)))
    }
    expect(connections.size).toBe(50)
    const actor = await agentOf(mia)
    const joined = Promise.all(watchers.map((w) => w.prepare()))
    const session = idIn(
      await actor.do('session', { id, command: { action: 'join', selection: 'Sheet1!A1', baseRevision: 1 } }),
      'session',
    )
    const first = await joined
    expect(new Set(first).size).toBe(1)
    const samples: number[] = []
    let other: string | undefined
    for (let sequence = 1; sequence <= 100; sequence++) {
      const atStart = sequence % 2 === 0
      const selection = atStart ? 'Sheet1!A1' : 'Sheet1!B1'
      const receives = Promise.all(watchers.map((w) => w.prepare()))
      const start = performance.now()
      const reply = await actor.do('session', {
        id,
        command: { action: 'select', selection, session, sequence, baseRevision: 1 },
      })
      const places = await receives
      samples.push(performance.now() - start)
      expect(reply).toMatchObject({ sequence: sequence + 1, selection, revision: 1 })
      if (sequence === 1) other = places[0]
      expect(other).not.toEqual(first[0])
      expect(places).toEqual(Array.from({ length: 50 }, () => (atStart ? first[0] : other)))
    }
    expect(numberIn(await boss.read(id, { what: 'outline' }))).toBe(1)
    expect(samples.every((ms) => Number.isFinite(ms) && ms >= 0)).toBe(true)
    expect(samples).toHaveLength(100)
    process.stdout.write('SELECTION_FANOUT_50_MS ' + JSON.stringify(samples) + '\n')
  } finally {
    for (const watcher of watchers) watcher.close()
    await files.close()
  }
}, 120000)
