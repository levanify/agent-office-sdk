import { Effect } from 'effect'
import { Lifetime } from '@office/draw/editor'
import { type LineState } from '@office/core'
import { afterEach, beforeEach, expect, it, vi } from 'vitest'
import { Calls } from './calls.ts'
import type { Door, Heard } from './door.ts'
import { offline } from './failure.ts'
import { LiveLine } from './live-line.ts'
import { Sayings, type Saying, type WaysBack } from './sayings.ts'
import { Store } from './store.ts'
import { promised, fromPromise, type Work } from './page-runner.ts'

beforeEach(() => {
  vi.useFakeTimers()
})
afterEach(() => {
  vi.useRealTimers()
})
function clock() {
  const began = Date.now(),
    at: number[] = []
  return {
    at,
    note: () => {
      at.push(Date.now() - began)
    },
  }
}
function lines(ticket: Work<string>, answers: boolean) {
  const life = new Lifetime(),
    { at, note } = clock(),
    moved: LineState[] = [],
    ends: Heard[] = [],
    back: (() => void)[] = []
  const door: Door = {
    ask: () => Effect.fail(offline()),
    dial: (_path, heard) => {
      note()
      ends.push(heard)
      if (!answers) queueMicrotask(heard.ended)
      return { send: () => undefined, close: () => undefined }
    },
    whenBack: (go) => {
      back.push(go)
      return () => undefined
    },
  }
  const line = new LiveLine({
    door,
    life,
    ticket,
    hello: (key) => ({ kind: 'watch', version: '1', ticket: key }),
    heard: () => undefined,
    moved: (state) => {
      moved.push(state)
    },
    failed: () => undefined,
    waitsForAnswer: () => true,
  })
  return { line, life, at, note, moved, ends, back }
}

it('E05 dials again after 0.2, 0.8, 2, 4 and then every 8 seconds, and at once when the network is back [cap:WORK-L1]', async () => {
  const { line, life, at, back } = lines(Effect.succeed('t'), false)
  line.dial()
  await vi.advanceTimersByTimeAsync(24_000)
  expect(at).toEqual([0, 200, 1_000, 3_000, 7_000, 15_000, 23_000])
  back[0]?.()
  await vi.advanceTimersByTimeAsync(0)
  expect(at).toHaveLength(8)
  life.close()
  await vi.advanceTimersByTimeAsync(60_000)
  expect(at).toHaveLength(8)
  expect(vi.getTimerCount()).toBe(0)
})
it('E01 gives up a line that says nothing for 8 seconds, and waits 5 seconds for a server that is looked after [cap:WORK-L1]', async () => {
  const { line, life, at, moved } = lines(Effect.succeed('t'), true)
  line.dial()
  await vi.advanceTimersByTimeAsync(8_200)
  expect(at).toEqual([0, 8_200])
  line.closedBy('maintenance')
  await vi.advanceTimersByTimeAsync(4_999)
  expect(at).toEqual([0, 8_200])
  await vi.advanceTimersByTimeAsync(1)
  expect(at).toEqual([0, 8_200, 13_200])
  expect(moved).toEqual(['offline', 'maintenance'])
  life.close()
  expect(vi.getTimerCount()).toBe(0)
})
it('E05 uses only the newest ticket when a line is dialled twice before the first ticket came [cap:WORK-L1]', async () => {
  const tickets: ((ticket: string) => void)[] = [],
    { line, life, at } = lines(
      fromPromise(() => new Promise((go) => tickets.push(go))),
      true,
    )
  line.dial()
  line.dial()
  tickets[1]?.('second')
  await vi.advanceTimersByTimeAsync(0)
  tickets[0]?.('first')
  await vi.advanceTimersByTimeAsync(0)
  expect(at).toEqual([0])
  life.close()
})
it('T21 asks four times, after 0.4, 1.2 and 3 seconds, and then says that the server cannot be reached [cap:WORK-K1]', async () => {
  const { at, note } = clock(),
    sent: unknown[] = [],
    life = new Lifetime()
  const calls = new Calls(
    {
      ask: ({ body }) => {
        note()
        sent.push(body)
        return Effect.fail(offline())
      },
      dial: () => ({ send: () => undefined, close: () => undefined }),
      whenBack: () => () => undefined,
    },
    life,
    () => undefined,
  )
  const ended = expect(promised(calls.act('create', { type: 'document', title: 'Plan' }))).rejects.toMatchObject({
    reason: 'offline',
  })
  await vi.advanceTimersByTimeAsync(10_000)
  await ended
  expect(at).toEqual([0, 400, 1_600, 4_600])
  expect(new Set(sent).size).toBe(1)
  life.close()
})
it('U04 shows a message for 7 seconds and one that can be taken back for 20, and takes back 100 at a time [cap:ACTION-UNDO]', async () => {
  const life = new Lifetime(),
    now = new Store<readonly Saying[]>([]),
    ways = new Store<WaysBack>(new Map()),
    asked: number[] = []
  const sayings = new Sayings(now, ways, life, (of) => {
    asked.push(of.length)
    return asked.length === 3 ? fromPromise(() => Promise.reject(offline())) : Effect.void
  })
  const said = () => now.view().map(({ message }) => message)
  sayings.say('Saved')
  sayings.sayMoved('Moved', ['h_1'])
  await vi.advanceTimersByTimeAsync(6_999)
  expect(said()).toEqual(['Saved', 'Moved'])
  await vi.advanceTimersByTimeAsync(1)
  expect(said()).toEqual(['Moved'])
  await vi.advanceTimersByTimeAsync(13_000)
  expect([said(), ways.view().size]).toEqual([[], 0])
  sayings.sayMoved(
    'Moved 250',
    Array.from({ length: 350 }, (_, at) => `h_${at}`),
  )
  ;[...ways.view().values()][0]?.()
  expect(said()).toEqual([])
  await vi.advanceTimersByTimeAsync(0)
  expect(asked).toEqual([100, 100, 100])
  expect(said()).toEqual([offline().message])
  life.close()
})
