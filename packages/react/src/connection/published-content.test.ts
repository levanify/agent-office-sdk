import { Lifetime } from '@office/draw/editor'
import { expect, it } from 'vitest'
import { Calls } from './calls.ts'
import type { Answered, Asked, Door } from './door.ts'
import { Papers } from './papers.ts'
import { Scope } from './resource.ts'
import { until } from './small-server-cases.ts'
import { Wire } from './wire.ts'

const about = { id: 'a_1', what: 'content', request: 'q_1', seen: 'q_1.1', generation: 'g1' }
function reading(reply: Readonly<Record<string, unknown>>) {
  const life = new Lifetime(),
    asked: Asked[] = []
  const answer: Answered = {
    status: 200,
    header: () => undefined,
    text: () => Promise.resolve(JSON.stringify({ ...about, ...reply })),
    bytes: () => Promise.resolve(new Uint8Array()),
  }
  const door: Door = {
    ask: (request) => {
      asked.push(request)
      return Promise.resolve(answer)
    },
    dial: () => ({ send: () => undefined, close: () => undefined }),
    whenBack: () => () => undefined,
  }
  const wire = new Wire(door, new Calls(door, life, () => undefined), () => Promise.resolve('ticket'))
  return { life, asked, papers: new Papers(wire, new Scope()) }
}

it('C09 reads document text and workbook cells through the published content shelf [cap:GATE-527]', async () => {
  const text = [{ place: 'paragraph 1', text: 'North', kind: 'paragraph' }]
  const cell = { state: 'typed', value: 4 }
  for (const [reply, shown] of [
    [
      { type: 'document', revision: 9, text },
      { text, rows: [], more: false },
    ],
    [
      { type: 'spreadsheet', revision: 9, range: 'Plan!A1', cells: [[cell]], next: '1' },
      { text: [], rows: [{ key: 'row 0', cells: [{ key: 'column 0', shown: cell }] }], more: true },
    ],
  ] as const) {
    const { life, asked, papers } = reading(reply)
    const content = papers.content.of('a_1 3 paragraph 1')
    life.follow(content.subscribe, () => undefined)
    await until(() => content.view().state !== 'loading', 'the content arrives')
    expect(content.view()).toMatchObject({ state: 'ready', value: shown })
    expect(asked.map(({ body }) => body)).toEqual([
      JSON.stringify({ id: 'a_1', what: 'content', place: 'paragraph 1', limit: 200 }),
    ])
    life.close()
  }
})
it('C09 keeps a saved range to its own revision [cap:GATE-527]', async () => {
  const { life, papers } = reading({ type: 'spreadsheet', revision: 9, range: 'Plan!A1', cells: [[]] })
  const range = Papers.savedOf(papers).ranges.of('a_1 3 Plan!A1')
  life.follow(range.subscribe, () => undefined)
  await until(() => range.view().state !== 'loading', 'the range is refused')
  expect(range.view()).toMatchObject({ state: 'failed', failure: { reason: 'changed_since' } })
  life.close()
})
