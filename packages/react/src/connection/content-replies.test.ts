import { scheduler } from 'node:timers/promises'
import { Effect } from 'effect'
import { Lifetime } from '@office/draw/editor'
import { expect, it } from 'vitest'
import { Calls } from './calls.ts'
import * as contentReplies from './content-replies.ts'
import type { Answered, Door } from './door.ts'
import { promised } from './page-runner.ts'
import { ServerWork } from './server-work.ts'
import { until } from './small-answer-cases.ts'

const done = { request: 'q_1', seen: 'q_1.1', generation: 'g1' }
const replies: Readonly<Record<string, object>> = {
  '/v1/fetch': { ...done, id: 'a_1', type: 'spreadsheet', what: 'outline', revision: 3 },
  '/v1/undo': { ...done, status: 'done' },
  '/v1/edit': { ...done, status: 'done', revision: 4 },
}
function client(content: () => Promise<typeof contentReplies>) {
  const life = new Lifetime(),
    sent: string[] = []
  const door: Door = {
    ask: ({ path }) => {
      sent.push(path)
      const answer: Answered = {
        status: 200,
        header: () => undefined,
        text: () => JSON.stringify(replies[path]),
        bytes: new Uint8Array(),
      }
      return Effect.succeed(answer)
    },
    dial: () => ({ send: () => undefined, close: () => undefined }),
    whenBack: () => () => undefined,
  }
  return { life, sent, calls: new Calls(door, life, () => undefined, content) }
}
const outline = { id: 'a_1', what: 'outline' } as const

it('U08 ends a read like a lost connection when its description does not arrive, and loads it again for the next one [cap:WORK-K1]', async () => {
  let isBack = false
  const unheard: unknown[] = [],
    hear = (reason: unknown): void => {
      unheard.push(reason)
    }
  process.on('unhandledRejection', hear)
  try {
    const { calls, sent } = client(() =>
      isBack ? Promise.resolve(contentReplies) : Promise.reject(new TypeError('Failed to fetch a part of the page')),
    )
    for (const name of ['fetch', 'fetch'] as const)
      await expect(promised(calls.act(name, outline))).rejects.toMatchObject({ reason: 'offline' })
    isBack = true
    await expect(promised(calls.act('fetch', outline))).resolves.toMatchObject({ id: 'a_1', revision: 3 })
    expect(sent).toEqual(['/v1/fetch', '/v1/fetch', '/v1/fetch'])
    await scheduler.wait(20)
    expect(unheard).toEqual([])
  } finally {
    process.off('unhandledRejection', hear)
  }
})

it('U08 asks at once and lets no change wait for the description of a read [cap:WORK-K1]', async () => {
  const { life, calls, sent } = client(() => new Promise(() => undefined)),
    read = Promise.allSettled([promised(calls.act('fetch', outline))])
  expect(sent).toEqual(['/v1/fetch'])
  await expect(promised(calls.act('undo', { request: 'q_1', of: ['c_1'] }))).resolves.toMatchObject({ status: 'done' })
  life.close()
  await expect(read).resolves.toMatchObject([{ status: 'rejected', reason: { reason: 'closed' } }])
})

it('E01 saves a change that the server makes once, also on a page that can never load the description of a read [cap:WORK-L1]', async () => {
  const { calls, sent } = client(() => Promise.reject(new TypeError('This part of the page is gone'))),
    told: string[] = []
  const work = new ServerWork({
    calls,
    id: 'a_1',
    connection: () => undefined,
    online: () => true,
    done: (changeId, { revision }) => told.push(`${changeId} is saved as ${revision}`),
    failed: (changeId, _, { reason }) => told.push(`${changeId} failed: ${reason}`),
  })
  work.add('g1-7', [{ edit: 'link', from: 'a_2' }], 'Linked a number', 3, [])
  await until(() => told.length > 0, 'the change is answered')
  expect(told).toEqual(['g1-7 is saved as 4'])
  expect(sent).toEqual(['/v1/fetch', '/v1/edit'])
  expect(work.waiting).toEqual([])
})
