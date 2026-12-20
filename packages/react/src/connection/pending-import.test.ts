import { Lifetime } from '@office/draw/editor'
import { afterEach, beforeEach, expect, it, vi } from 'vitest'
import { Calls } from './calls.ts'
import type { Answered, Asked, Door } from './door.ts'
import { Library } from './library.ts'
import { Scope } from './resource.ts'
import { Wire } from './wire.ts'

const ok = (body: object): Answered => ({
  status: 200, header: () => undefined, bytes: () => Promise.resolve(new Uint8Array()),
  text: () => Promise.resolve(JSON.stringify({ ...body, request: 'q_1', seen: 'q_1.1', generation: 'g1' })),
})
function client(ask: Door['ask']) {
  const life = new Lifetime(), sent: Asked[] = [], ended: string[] = []
  const door: Door = {
    ask: (request) => { sent.push(request); return ask(request) },
    dial: () => ({ send: () => undefined, close: () => undefined }),
    whenBack: () => () => undefined,
  }
  const calls = new Calls(door, life, () => { ended.push('signed out') })
  const wire = new Wire(door, calls, () => Promise.resolve('ticket'))
  return { life, sent, ended, calls, wire, library: new Library(wire, new Scope()) }
}
beforeEach(() => { vi.useFakeTimers() })
afterEach(() => { vi.useRealTimers() })
const state = (pending: Promise<unknown>) => Promise.race([pending, Promise.resolve('pending')])

it('U08 P04 abandons the previous file while bytes are pending and imports for the new caller [cap:WORK-K1]', async () => {
  const { calls, sent, library, life } = client(({ path }) => {
    if (path === '/v1/upload') return Promise.resolve(ok({ uploadId: 'up_1', arrived: false, url: '/transfer' }))
    if (path === '/transfer') return Promise.resolve(ok({}))
    if (path === '/v1/create') return Promise.resolve(ok({ status: 'done', id: 'a_1', type: 'spreadsheet', in: 'w_1', existed: false, revision: 0, change: 'h_1' }))
    throw new Error('Unexpected request')
  })
  const reading = Promise.withResolvers<void>(), bytes = Promise.withResolvers<Uint8Array>()
  const old = Promise.allSettled([library.upload({ name: 'Before.csv', size: 3, bytes: () => { reading.resolve(); return bytes.promise } }, undefined)])
  await reading.promise
  calls.forgetPerson()
  await vi.advanceTimersByTimeAsync(0)
  const before = await state(old)
  const data = new TextEncoder().encode('4,5')
  expect(await library.upload({ name: 'Now.csv', size: data.length, bytes: () => Promise.resolve(data) }, undefined)).toMatchObject({ id: 'a_1' })
  bytes.resolve(new TextEncoder().encode('1,2'))
  await old
  expect(sent.map(({ path }) => path)).toEqual(['/v1/upload', '/v1/upload', '/transfer', '/v1/create'])
  expect(sent[2]?.body).toEqual(data)
  expect(library.entry('a_1')?.title).toBe('Now')
  expect(before).toMatchObject([{ status: 'rejected', reason: { reason: 'someone_else' } }])
  life.close()
})

it('U08 releases stalled action headers and text and binary bodies when disposed [cap:WORK-K1]', async () => {
  const headers = Promise.withResolvers<Answered>(), text = Promise.withResolvers<string>(), bytes = Promise.withResolvers<Uint8Array>()
  const decoding = Promise.withResolvers<void>(), downloading = Promise.withResolvers<void>()
  const { calls, life, wire, sent, ended } = client(({ path }) => {
    if (path === '/v1/create') return headers.promise
    if (path === '/v1/search') return Promise.resolve({ ...ok({}), status: 401, text: () => { decoding.resolve(); return text.promise } })
    return Promise.resolve({ ...ok({}), bytes: () => { downloading.resolve(); return bytes.promise } })
  })
  const outcomes = Promise.allSettled([calls.act('create', { type: 'document', title: 'Pending' }), calls.act('search', {}), wire.font('regular')])
  await Promise.all([decoding.promise, downloading.promise])
  life.close()
  await vi.advanceTimersByTimeAsync(0)
  const closed = await state(outcomes)
  headers.reject(new Error('Late failure'))
  text.resolve('{}')
  bytes.resolve(new Uint8Array([1]))
  await outcomes
  expect(ended).toEqual([])
  expect(sent).toHaveLength(3)
  const rejected = { status: 'rejected', reason: { reason: 'closed' } }
  expect(closed).toMatchObject([rejected, rejected, rejected])
})

it('U08 closes a pending host import before the byte reader returns [cap:WORK-K1]', async () => {
  const { life, library, sent } = client(() => Promise.resolve(ok({ uploadId: 'up_2', arrived: false, url: '/transfer' })))
  const reading = Promise.withResolvers<void>(), bytes = Promise.withResolvers<Uint8Array>()
  const pending = Promise.allSettled([library.upload({ name: 'Pending.csv', size: 3, bytes: () => { reading.resolve(); return bytes.promise } }, undefined)])
  await reading.promise
  life.close()
  await vi.advanceTimersByTimeAsync(0)
  const before = await state(pending)
  bytes.reject(new Error('The host stopped'))
  await pending
  expect(sent.map(({ path }) => path)).toEqual(['/v1/upload'])
  expect(before).toMatchObject([{ status: 'rejected', reason: { reason: 'closed' } }])
})
