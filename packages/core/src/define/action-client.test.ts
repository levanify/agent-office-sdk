import { expect, it } from 'vitest'
import * as core from '../public.ts'

it('T13 isolates a prepared typed edit across ambiguous retries [cap:WORK-K1]', async () => {
  expect(typeof core.actionClient).toBe('function')
  const attempts: unknown[] = []
  const values = [[12]]
  const input = {
    id: 'f_1',
    request: 'q_1',
    seen: ['q_1.1'],
    changeId: 'g1-test',
    baseRevision: 4,
    edits: [{ edit: 'setCells', at: 'Sheet1!A1', values }],
  }
  const expected = structuredClone(input)
  const client = core.actionClient(async (name, body) => {
    expect(name).toBe('edit')
    attempts.push(body)
    if (attempts.length === 1) return core.refuse('unreachable', 'Response lost')
    return { request: 'q_1', seen: 'q_1.2', generation: 'g1', revision: 5, status: 'done', change: 'h_1', extra: true }
  })
  const prepared = client.prepare('edit', input)
  if (core.isRefusal(prepared)) throw Error(prepared.message)
  values.push([45])
  input.seen.push('q_1.3')
  input.baseRevision = 99
  input.changeId = 'g1-next'
  expect(attempts).toEqual([])
  expect(await prepared.send()).toMatchObject({ refused: 'unreachable' })
  expect(attempts).toHaveLength(1)
  const done = await prepared.send()
  if (core.isRefusal(done)) throw Error(done.message)
  const revision: number | undefined = done.revision
  expect(revision).toBe(5)
  expect(done).toMatchObject({ extra: true })
  expect(attempts).toEqual([expected, expected])
  expect(attempts[0]).not.toBe(attempts[1])
})

it('T13 validates both directions without dispatching unknown fields [cap:WORK-K1]', async () => {
  const sent: string[] = []
  const client = core.actionClient(async (name) => {
    sent.push(name)
    return { results: [{}] }
  })
  const bad = { query: 'budget', extra: 'unrecognized' }
  expect(client.prepare('search', bad)).toMatchObject({ refused: 'invalid' })
  expect(sent).toEqual([])
  expect(await client.act('search', { query: 'budget' })).toMatchObject({ refused: 'invalid' })
  expect(sent).toEqual(['search'])
  const refusal = core.refuse('not_allowed', 'Viewer')
  expect(await core.actionClient(async () => refusal).act('search', {})).toBe(refusal)
})

it('T13 preserves transport failures and rejects non-JSON edit data before a call [cap:WORK-K1]', async () => {
  const client = core.actionClient(async () => {
    throw Error('Transport implementation failed')
  })
  const input = { id: 'f_1', request: 'q_1', seen: ['q_1.1'], changeId: 'g1-abc', baseRevision: 4 }
  for (const value of [Infinity, NaN, 1n, () => 0, undefined]) {
    const edits = [{ edit: 'setCells', at: 'Sheet1!A1', values: [[value]] }]
    expect(client.prepare('edit', { ...input, edits })).toMatchObject({ refused: 'invalid' })
  }
  await expect(client.act('search', {})).rejects.toThrow('Transport implementation failed')
})
