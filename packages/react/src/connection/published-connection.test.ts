import { Effect } from 'effect'
import { afterEach, beforeEach, expect, it, vi } from 'vitest'
import { Lifetime } from '@office/draw/editor'
import { Connection } from './connection.ts'
import type { Answered, Door } from './door.ts'
import { Failure, offline } from './failure.ts'
import { Office } from './office.ts'
import { publishedConnection } from './published-connection.ts'

const answered = (status: number, reply: object): Answered => ({
  status,
  header: () => undefined,
  text: () => JSON.stringify(reply),
  bytes: new Uint8Array([1, 2]),
})
const me = {
  person: { id: 'ana', name: 'Ana', colour: '#000' },
  organisation: { id: 'o_1', name: 'One' },
  administrator: false,
  generation: 'g1',
}
const unused = (): never => {
  throw new Error('No editor needed here')
}

function application() {
  const sent: string[] = [],
    state = { isAway: false }
  const door: Door = {
    ask: ({ path }) =>
      Effect.suspend(() => {
        sent.push(path)
        if (state.isAway) return Effect.fail(offline())
        if (path === '/v1/me') return Effect.succeed(answered(200, me))
        if (path === '/v1/people') return Effect.succeed(answered(200, { people: [] }))
        if (path === '/v1/share')
          return Effect.succeed(
            answered(403, { error: { refused: 'not_allowed', message: 'Only an owner can share this file' } }),
          )
        return Effect.succeed(answered(200, {}))
      }),
    dial: unused,
    whenBack: () => () => undefined,
  }
  const office = new Office({ server: 'http://localhost' })
  Office.connected(
    office,
    (host) =>
      new Connection(host, door, () => {
        const unopened = Effect.sync(unused)
        return { spreadsheet: unopened, deck: unopened, document: unopened }
      }),
    publishedConnection,
  )
  return { connection: office.join(unused), sent, state }
}
const rejected = (work: Promise<unknown>): Promise<unknown> =>
  Effect.runPromise(Effect.flip(Effect.tryPromise({ try: () => work, catch: (error) => error })))

beforeEach(() => {
  vi.stubGlobal('document', { visibilityState: 'visible' })
})
afterEach(() => {
  vi.unstubAllGlobals()
})

it('C01 signs a person out as soon as an application calls signOut, also when it does not wait [cap:GATE-527]', async () => {
  const { connection, sent } = application()
  void connection.signOut()
  expect(sent).toEqual(['/access/signout'])
  await connection.session.signOut()
  expect(sent.filter((path) => path === '/access/signout')).toHaveLength(2)
})

it('C01 starts share, refresh, act and send at once and gives promises [cap:GATE-527]', async () => {
  const { connection, sent } = application()
  const started = [
    connection.share('a_1', { kind: 'restrict', on: true }),
    connection.people.refresh(),
    connection.calls.send({ method: 'GET', path: '/v1/plan' }),
  ]
  for (const one of started) expect(one).toBeInstanceOf(Promise)
  expect(sent).toEqual(expect.arrayContaining(['/v1/share', '/v1/people', '/v1/plan']))
  await Promise.allSettled(started)
  const answer = await connection.calls.send({ method: 'GET', path: '/v1/plan' })
  expect([answer.status, await answer.text(), await answer.bytes()]).toEqual([200, '{}', new Uint8Array([1, 2])])
})

it('C01 rejects with the error that says why, as published applications read it [cap:GATE-527]', async () => {
  const { connection, state } = application()
  const refusal = await rejected(connection.calls.act('share', { id: 'a_1', change: { kind: 'restrict', on: true } }))
  expect(refusal).toBeInstanceOf(Error)
  expect(refusal).toBeInstanceOf(Failure)
  expect(refusal).toMatchObject({ reason: 'not_allowed', message: 'Only an owner can share this file' })
  expect(String(refusal)).toBe('Error: Only an owner can share this file')
  state.isAway = true
  expect(await rejected(connection.pages.places())).toMatchObject({ name: 'Error', reason: 'offline' })
})

it('C01 checks a reply with the schema that a published application gives [cap:GATE-527]', async () => {
  const { connection } = application()
  const named = {
    safeParse: (value: unknown) =>
      typeof value === 'object' && value !== null && 'person' in value
        ? { success: true as const, data: 'a person' }
        : { success: false as const },
  }
  const person = await connection.calls.send({ method: 'GET', path: '/v1/me' })
  expect(await connection.calls.read(person, named)).toBe('a person')
  const empty = await connection.calls.send({ method: 'GET', path: '/v1/plan' })
  expect(await rejected(connection.calls.read(empty, named))).toMatchObject({ reason: 'unreadable' })
})

it('C01 keeps one resource for one key and lets an application expire it [cap:GATE-527]', async () => {
  const { connection, sent } = application()
  const first = connection.access.of('a_1')
  expect(connection.access.of('a_1')).toBe(first)
  const life = new Lifetime()
  life.follow(connection.people.subscribe, () => undefined)
  await vi.waitFor(() => {
    expect(connection.people.view().state).toBe('ready')
  })
  connection.people.near()
  expect(sent.filter((path) => path === '/v1/people')).toHaveLength(1)
  connection.people.expire()
  connection.people.near()
  expect(sent.filter((path) => path === '/v1/people')).toHaveLength(2)
  life.close()
})
