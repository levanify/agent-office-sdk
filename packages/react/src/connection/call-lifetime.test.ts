import { Effect } from 'effect'
import { Lifetime } from '@office/draw/editor'
import { expect, it, vi } from 'vitest'
import { Calls } from './calls.ts'
import type { Asked, Door } from './door.ts'
import { offline } from './failure.ts'
import { promised } from './page-runner.ts'

function client() {
  const life = new Lifetime(),
    sent: Asked[] = []
  const door: Door = {
    ask: (request) => {
      sent.push(request)
      return Effect.fail(offline())
    },
    dial: () => ({ send: () => undefined, close: () => undefined }),
    whenBack: () => () => undefined,
  }
  return { life, sent, calls: new Calls(door, life, () => undefined) }
}

it('U08 settles the pending remote action when the client closes during backoff [cap:WORK-K1]', async () => {
  vi.useFakeTimers()
  try {
    const { life, calls, sent } = client()
    const pending = Promise.allSettled([promised(calls.act('search', {}))])
    await vi.advanceTimersByTimeAsync(0)
    expect(vi.getTimerCount()).toBe(1)
    life.close()
    await vi.runAllTimersAsync()
    expect(await Promise.race([pending, Promise.resolve('pending')])).toMatchObject([
      { status: 'rejected', reason: { reason: 'closed' } },
    ])
    expect(sent).toHaveLength(1)
    expect(vi.getTimerCount()).toBe(0)
  } finally {
    vi.useRealTimers()
  }
})

it('U08 never sends another action through a disposed client [cap:WORK-K1]', async () => {
  const { life, calls, sent } = client()
  life.close()
  const failure = Promise.allSettled([promised(calls.act('search', {}))])
  expect(sent).toHaveLength(0)
  await expect(failure).resolves.toMatchObject([{ status: 'rejected', reason: { reason: 'closed' } }])
})

it('T21 keeps one change ID across lost replies and stops retrying on sign-out [cap:WORK-K1]', async () => {
  vi.useFakeTimers()
  try {
    const { calls, sent } = client()
    const done = expect(promised(calls.act('create', { type: 'document', title: 'Plan' }))).rejects.toMatchObject({
      reason: 'someone_else',
    })
    await vi.advanceTimersToNextTimerAsync()
    expect(sent).toHaveLength(2)
    expect(sent[0]?.body).toContain('"changeId":"g1-')
    expect(sent[1]?.body).toEqual(sent[0]?.body)
    calls.forgetPerson()
    await vi.runAllTimersAsync()
    await done
    expect(sent).toHaveLength(2)
  } finally {
    vi.useRealTimers()
  }
})
