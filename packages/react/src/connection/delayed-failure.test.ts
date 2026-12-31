import { Effect } from 'effect'
import { Lifetime } from '@office/draw/editor'
import { expect, it } from 'vitest'
import { Calls } from './calls.ts'
import type { Answered, Asked, Door } from './door.ts'
import { promised, fromPromise, type Work } from './page-runner.ts'

const said = (status: number, text: string): Answered => ({
  status,
  text: () => text,
  bytes: new Uint8Array(),
  header: () => undefined,
})
const json = (status: number, value: unknown): Work<Answered> => Effect.succeed(said(status, JSON.stringify(value)))
const invalid = () => json(400, { error: { refused: 'invalid' } })
const catalog = { actions: { search: { input: { properties: { query: {} } } } } }
const found = () => json(200, { results: [], request: 'q_1', seen: 'q_1.1', generation: 'g1' })

function delayed(status: number) {
  const reading = Promise.withResolvers<void>(),
    body = Promise.withResolvers<string>()
  return {
    reading: reading.promise,
    finish: (value: unknown) => {
      body.resolve(JSON.stringify(value))
    },
    answer: fromPromise(async () => {
      reading.resolve()
      return said(status, await body.promise)
    }),
  }
}
function connection(reply: (request: Asked) => Work<Answered>) {
  const paths: string[] = [],
    ended: (string | undefined)[] = [],
    life = new Lifetime()
  const door: Door = {
    ask: (request) => {
      paths.push(request.path)
      return reply(request)
    },
    dial: () => ({ send: () => undefined, close: () => undefined }),
    whenBack: () => () => undefined,
  }
  const calls = new Calls(door, life, (why) => {
    ended.push(why)
  })
  return { calls, paths, ended, life }
}

it('U08 keeps a late sign-out response from ending the replacement session or a closed client [cap:WORK-K1]', async () => {
  for (const reason of ['someone_else', 'closed', 'signed_out']) {
    const late = delayed(401),
      { calls, life, ended } = connection(() => late.answer)
    const result = Promise.allSettled([promised(calls.act('search', {}))])
    await late.reading
    if (reason === 'closed') life.close()
    if (reason === 'someone_else') calls.forgetPerson()
    late.finish({ error: { refused: 'closed', message: 'Session ended' } })
    expect(ended).toEqual([])
    expect(await result).toMatchObject([{ status: 'rejected', reason: { reason } }])
    expect(ended).toEqual(reason === 'signed_out' ? ['Session ended'] : [])
    life.close()
  }
})

it('U08 C08 never starts compatibility negotiation for a previous caller after decoding a late refusal [cap:WORK-K1]', async () => {
  const late = delayed(400)
  const { calls, paths, life } = connection(({ path, body }) =>
    path === '/v1/description' ? json(200, catalog) : String(body).includes('limit') ? late.answer : found(),
  )
  const old = Promise.allSettled([promised(calls.act('search', { query: 'Earlier', limit: 1 }))])
  await late.reading
  calls.forgetPerson()
  late.finish({ error: { refused: 'invalid' } })
  expect(await old).toMatchObject([{ status: 'rejected', reason: { reason: 'someone_else' } }])
  expect(paths).toEqual(['/v1/search'])
  expect((await promised(calls.act('search', { query: 'Current' }))).results).toEqual([])
  life.close()
})

it('C08 U08 leaves current discovery cached when a previous caller finishes later [cap:WORK-K1]', async () => {
  const late = delayed(200),
    descriptions: string[] = []
  const { calls, paths, life } = connection(({ path, body }) => {
    if (path !== '/v1/description') return String(body).includes('limit') ? invalid() : found()
    descriptions.push(path)
    return descriptions.length === 1 ? late.answer : json(200, catalog)
  })
  const old = Promise.allSettled([promised(calls.act('search', { query: 'Earlier', limit: 1 }))])
  await late.reading
  calls.forgetPerson()
  const search = () => promised(calls.act('search', { query: 'Current', limit: 1 }))
  expect((await search()).results).toEqual([])
  late.finish(catalog)
  expect(await old).toMatchObject([{ status: 'rejected', reason: { reason: 'someone_else' } }])
  expect((await search()).results).toEqual([])
  expect(descriptions).toHaveLength(2)
  expect(paths.filter((path) => path === '/v1/search')).toHaveLength(5)
  life.close()
})
