import { describe, expect, it } from 'vitest'
import { actions } from '@office/core'
import { Lifetime } from '@office/draw/editor'
import { z } from 'zod'
import { Calls } from './calls.ts'
import type { Answered, Asked, Door } from './door.ts'

const Edits = z.object({ edits: z.array(z.looseObject({ edit: z.string() })).optional() }), knownEdits = ['setCells', 'rename']
const older: ReadonlyMap<string, z.ZodType> = new Map<string, z.ZodType>([['search', actions.search.input.omit({ limit: true, type: true })], ['fetch', actions.fetch.input], ['edit', actions.edit.input]])
const answered = (status: number, body: unknown): Answered => ({ status, header: () => undefined, text: () => Promise.resolve(JSON.stringify(body)), bytes: () => Promise.resolve(new Uint8Array()) })
const refused = (status: number, word: string, message: string): Answered => answered(status, { error: { refused: word, message } })
function olderServer() {
  const asked: Asked[] = [], state = { describes: true }
  const answer = ({ path, body }: Asked): Answered => {
    const name = path.replace('/v1/', ''), takes = older.get(name)
    if (path === '/v1/description') return state.describes ? answered(200, { version: '0.0.9', actions: Object.fromEntries([...older].map(([n, input]) => [n, { input: z.toJSONSchema(input, { io: 'input', unrepresentable: 'any' }) }])), edits: { file: knownEdits.map((n) => ({ name: n })) } }) : refused(404, 'not_found', 'There is nothing at this address')
    if (takes === undefined) return refused(404, 'not_found', 'There is nothing at this address')
    const input: unknown = z.unknown().parse(JSON.parse(typeof body === 'string' ? body : '')), read = takes.safeParse(input), strange = Edits.safeParse(input).data?.edits?.some((e) => !knownEdits.includes(e.edit)) === true
    if (!read.success || strange) return refused(400, 'invalid', read.error?.issues[0]?.message ?? 'There is no such edit')
    return name === 'search' ? answered(200, { results: [], request: 'q_1', seen: 'q_1.1', generation: 'g1' }) : refused(404, 'not_found', 'This file does not exist, or you may not see it')
  }
  const door: Door = { ask: (one) => { asked.push(one); return Promise.resolve(answer(one)) }, dial: () => ({ send: () => undefined, close: () => undefined }), whenBack: () => () => undefined }
  return { calls: new Calls(door, new Lifetime(), () => undefined), paths: () => asked.map((a) => a.path.replace('/v1/', '')), last: () => asked.at(-1)?.body, state }
}
describe('a new page with a server of last year', () => {
  it('C08 leaves out an input that only shapes the answer, and asks only once what the server knows', async () => {
    const { calls, paths, last } = olderServer()
    expect((await calls.act('search', { query: 'margin', limit: 20 })).results).toEqual([])
    expect(last()).toBe('{"query":"margin"}')
    await calls.act('search', { query: 'margin', limit: 20 })
    expect(paths()).toEqual(['search', 'description', 'search', 'search', 'search'])
  })
  it('C08 never leaves out an input that changes what is asked, and says that the server must be updated', async () => {
    const { calls } = olderServer(), edits = [{ edit: 'addSparkline', at: 'A1' }]
    await expect(calls.act('search', { query: 'margin', type: 'deck' })).rejects.toMatchObject({ reason: 'old_server', message: 'This server does not know "type" in "search" yet. Ask whoever looks after it to update it. Nothing was changed' })
    await expect(calls.act('merge', { id: 'a_1', draft: 'd_1', baseRevision: 1 })).rejects.toMatchObject({ reason: 'old_server' })
    await expect(calls.act('edit', { id: 'a_1', request: 'q_1', seen: ['q_1.1'], baseRevision: 1, edits })).rejects.toMatchObject({ reason: 'old_server', message: expect.stringContaining('the edit "addSparkline"') })
  })
  it('C08 passes on the answer of the server when both know the same, also when it cannot describe itself', async () => {
    const { calls, state } = olderServer()
    await expect(calls.act('fetch', { id: 'a_none' })).rejects.toMatchObject({ reason: 'not_found', message: 'This file does not exist, or you may not see it' })
    const silent = olderServer()
    silent.state.describes = false
    await expect(silent.calls.act('search', { query: 'margin', limit: 20 })).rejects.toMatchObject({ reason: 'invalid' })
    expect(state.describes).toBe(true)
  })
})
