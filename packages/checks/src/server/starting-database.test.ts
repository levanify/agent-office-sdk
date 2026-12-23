import { connect, createServer, type AddressInfo } from 'node:net'
import { CannotStart, startServer } from '@office/server'
import { afterAll, beforeAll, expect, it } from 'vitest'
import { z } from 'zod'
import { makePlace, saying, type Place } from './test-office.ts'

let place: Place
beforeAll(async () => {
  place = await makePlace()
}, 120_000)
afterAll(async () => {
  await place.drop()
})
const Port = z.object({ port: z.number() })
const portOf = (address: AddressInfo | string | null): number => Port.parse(address).port
const stillStarting = (): Buffer => {
  const fields = Buffer.from('SFATAL\0VFATAL\0C57P03\0Mthe database system is starting up\0\0'),
    head = Buffer.from('E\0\0\0\0')
  head.writeInt32BE(fields.length + 4, 1)
  return Buffer.concat([head, fields])
}
const listening = async (refusals: number) => {
  const real = new URL(place.database.owner)
  let asked = 0
  const door = createServer((client) => {
    client.on('error', () => client.destroy())
    if (++asked <= refusals) {
      client.once('data', () => client.end(stillStarting()))
      return
    }
    const database = connect(Number(real.port), real.hostname)
    database.on('error', () => client.destroy())
    client.on('close', () => database.destroy())
    client.pipe(database).pipe(client)
  })
  await new Promise<void>((go) => door.listen(0, '127.0.0.1', go))
  return { port: portOf(door.address()), asked: () => asked, stop: () => new Promise((go) => door.close(go)) }
}
const startAt = (port: number, tell: (line: string) => void = () => undefined) => {
  const owner = new URL(place.database.owner)
  owner.hostname = '127.0.0.1'
  owner.port = String(port)
  return startServer({
    database: { owner: owner.toString(), password: place.database.password },
    files: place.folder,
    address: 'http://localhost:1',
    port: 0,
    host: '127.0.0.1',
    server: 'starting database',
    tell,
  })
}

it('V01 waits for a database that is still starting, says so once and then starts [cap:WORK-H4]', async () => {
  const door = await listening(2),
    told: string[] = []
  try {
    const { office } = await startAt(door.port, (line) => told.push(line))
    await office.close()
    expect(door.asked()).toBeGreaterThan(2)
    expect(told.filter((line) => line.includes('The database is still starting'))).toHaveLength(1)
  } finally {
    await door.stop()
  }
}, 60_000)
it('V01 says in plain words at once that no database answers at an address [cap:WORK-H4]', async () => {
  const door = await listening(0)
  await door.stop()
  const refused = startAt(door.port)
  await expect(refused).rejects.toBeInstanceOf(CannotStart)
  await expect(refused).rejects.toMatchObject({ message: saying('The database does not answer') })
}, 60_000)
