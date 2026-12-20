import { Lifetime } from '@office/draw/editor'
import { expect, it, vi } from 'vitest'
import { Calls } from './calls.ts'
import type { Asked, Door } from './door.ts'
import { offline } from './failure.ts'

function client() {
  const life = new Lifetime(), sent: Asked[] = []
  const door: Door = {
    ask: (request) => { sent.push(request); return Promise.reject(offline()) },
    dial: () => ({ send: () => undefined, close: () => undefined }),
    whenBack: () => () => undefined,
  }
  return { life, sent, calls: new Calls(door, life, () => undefined) }
}

it('U08 settles an offline action when the client closes during backoff [cap:WORK-K1]', async () => {
  vi.useFakeTimers()
  try {
    const { life, calls, sent } = client(), failures: unknown[] = []
    const pending = calls.act('search', {}).catch((error: unknown) => { failures.push(error) })
    await vi.advanceTimersByTimeAsync(0)
    expect(vi.getTimerCount()).toBe(1)
    life.close()
    await vi.runAllTimersAsync()
    expect(failures).toMatchObject([{ reason: 'closed' }])
    await pending
    expect(sent).toHaveLength(1)
    expect(vi.getTimerCount()).toBe(0)
  } finally { vi.useRealTimers() }
})

it('U08 never submits a new request through a disposed client [cap:WORK-K1]', async () => {
  const { life, calls, sent } = client()
  life.close()
  const failure = calls.act('search', {}).catch((error: unknown) => error)
  expect(sent).toHaveLength(0)
  await expect(failure).resolves.toMatchObject({ reason: 'closed' })
})

it('T21 keeps one change ID across lost replies and stops retrying on sign-out [cap:WORK-K1]', async () => {
  vi.useFakeTimers()
  try {
    const { calls, sent } = client()
    const done = calls.act('create', { type: 'document', title: 'Plan' }).catch((error: unknown) => error)
    await vi.advanceTimersToNextTimerAsync()
    expect(sent).toHaveLength(2)
    expect(sent[0]?.body).toContain('"changeId":"g1-')
    expect(sent[1]?.body).toEqual(sent[0]?.body)
    calls.forgetPerson()
    await vi.runAllTimersAsync()
    await expect(done).resolves.toMatchObject({ reason: 'someone_else' })
    expect(sent).toHaveLength(2)
  } finally { vi.useRealTimers() }
})
