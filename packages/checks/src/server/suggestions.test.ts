import { refuse } from '@office/core'
import type { Office } from '@office/server'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { z } from 'zod'
import { Browser } from './browser.ts'
import { overHttp } from './over-http.ts'
import { agentOf, Caller, company, good, idIn, joins, listIn, makePlace, openOffice, saying, type Company, type Place } from './test-office.ts'

const Clash = z.looseObject({ item: z.string(), place: z.string(), choices: z.array(z.string()), choice: z.string().optional(), suggests: z.string().optional(), suggestsWhy: z.string().optional(), suggestedBy: z.string().optional() })
const Told = z.object({ result: z.object({ isError: z.boolean().optional(), structuredContent: z.record(z.string(), z.unknown()) }) }), Refused = z.object({ error: z.object({ refused: z.string(), message: z.string() }) })
const Tools = z.object({ result: z.object({ tools: z.array(z.object({ name: z.string(), description: z.string() })) }) })

describe('what an agent suggests in a review', () => {
  let place: Place, office: Office, acme: Company, boss: Caller, mia: Caller, origin: string
  const mcp = (key: string, method: string, params: Readonly<Record<string, unknown>> = {}) => new Browser(origin).post('/mcp', { jsonrpc: '2.0', id: 1, method, params }, { accept: 'application/json, text/event-stream', authorization: `Bearer ${key}` })
  const overMcp = ({ key }: Caller): Caller => new Caller(office, key, async (_key, name, input) => {
    const { result: { isError, structuredContent } } = Told.parse((await mcp(key, 'tools/call', { name, arguments: input })).json)
    if (isError !== true) return structuredContent
    const { error } = Refused.parse(structuredContent)
    return refuse(error.refused, error.message)
  })
  beforeAll(async () => {
    place = await makePlace()
    const first = openOffice(place), { port } = await first.listen({ port: 0 })
    await first.close()
    origin = `http://127.0.0.1:${port}`
    office = openOffice(place, { origin })
    await office.listen({ port })
    acme = await company(office, 'acme')
    boss = overHttp(acme.boss, origin).caller
    mia = overHttp(await joins(office, acme, 'mia', 'editor'), origin).caller
  }, 60_000)
  afterAll(async () => { await office.close(); await place.drop() })
  const clashesOf = async (who: Caller, id: string, draft: string) => listIn(await who.do('fetch', { id, what: 'draft', draft }), 'clashes', Clash)
  const suggests = (who: Caller, draft: string, item: string, choice: string, why?: string) => who.send('decide', { id: draft, item, choice, changeId: who.changeId(), ...(why === undefined ? {} : { why }) })
  const inReview = async (title: string) => {
    const id = await boss.note(title, [10, 20], acme.shared), draft = idIn(await boss.edit(id, [{ edit: 'setLine', at: 'L1', to: { number: 11 } }], { draft: 'new' }), 'draft'), merge = () => boss.do('merge', { id, draft, baseRevision: 1 })
    await mia.edit(id, [{ edit: 'setLine', at: 'L1', to: { number: 12 } }])
    expect(await merge()).toMatchObject({ status: 'needs_review' })
    const items = await clashesOf(mia, id, draft), line = items.find((i) => i.choices.length === 2)?.item ?? ''
    return { id, draft, line, merge, items }
  }

  it('T16 keeps what an agent suggests over HTTP or MCP, with its reason, and a person takes it', async () => {
    for (const agent of [overHttp(await agentOf(boss), origin).caller, overMcp(await agentOf(boss))]) {
      const { id, draft, line, merge, items } = await inReview('Suggested')
      expect(await suggests(agent, draft, line, 'draft', 'It matches the signed contract')).toMatchObject({ status: 'suggested', reviewUrl: saying(`/review/${id}`) })
      for (const { item } of items) if (item !== line) expect(await suggests(agent, draft, item, 'draft')).toMatchObject({ status: 'suggested' })
      const shown = await clashesOf(mia, id, draft), its = shown.find((i) => i.item === line)
      expect(its).toMatchObject({ suggests: 'draft', suggestsWhy: 'It matches the signed contract', suggestedBy: 'Claude, for boss' })
      expect(shown.map((i) => i.choice)).toEqual(shown.map(() => undefined))
      expect(await merge()).toMatchObject({ status: 'needs_review' })
      expect((await clashesOf(mia, id, draft)).map((i) => i.suggests)).toEqual(shown.map(() => 'draft'))
      expect(await boss.lines(id)).toEqual(['12', '20'])
      for (const { item, suggests: side = '' } of shown) await mia.do('decide', { id: draft, item, choice: side })
      expect(await merge()).toMatchObject({ status: 'merged' })
      expect(await boss.lines(id)).toEqual(['11', '20'])
    }
  })
  it('T16 drops a suggestion when the numbers that it was about change', async () => {
    const agent = overMcp(await agentOf(boss)), { id, draft, line, merge } = await inReview('Moved on')
    good(await suggests(agent, draft, line, 'main', 'Newer'))
    await mia.edit(id, [{ edit: 'setLine', at: 'L1', to: { number: 13 } }])
    await merge()
    expect((await clashesOf(boss, id, draft)).map((i) => [i.suggests, i.suggestsWhy])).toEqual((await clashesOf(boss, id, draft)).map(() => [undefined, undefined]))
    expect(await suggests(agent, draft, line, 'main')).toMatchObject({ refused: 'changed_since' })
  })
  it('T16 lets an agent change its suggestion, and not what a person has decided', async () => {
    const agent = overMcp(await agentOf(boss)), { id, draft, line } = await inReview('Second thoughts')
    good(await suggests(agent, draft, line, 'main', 'First'))
    good(await suggests(agent, draft, line, 'draft'))
    const now = (await clashesOf(mia, id, draft)).find((i) => i.item === line)
    expect([now?.suggests, now?.suggestsWhy]).toEqual(['draft', undefined])
    expect(await suggests(agent, draft, line, 'merged')).toMatchObject({ refused: 'invalid' })
    await mia.do('decide', { id: draft, item: line, choice: 'main' })
    expect(await suggests(agent, draft, line, 'draft')).toMatchObject({ refused: 'invalid' })
    expect((await clashesOf(mia, id, draft)).find((i) => i.item === line)?.choice).toBe('main')
  })
  it('T16 takes no suggestion from an agent that may not open the draft, or only reads', async () => {
    const { id, draft, line } = await inReview('Not for all'), vic = await joins(office, acme, 'vic', 'viewer'), other = await company(office, 'rival')
    for (const who of [vic, other.boss]) for (const agent of [overHttp(await agentOf(who), origin).caller, overMcp(await agentOf(who))]) expect(await suggests(agent, draft, line, 'draft')).toMatchObject({ refused: 'not_found' })
    expect(await suggests(overHttp(await agentOf(boss, true), origin).caller, draft, line, 'draft')).toMatchObject({ refused: 'not_allowed' })
    expect((await clashesOf(boss, id, draft)).map((i) => i.suggests)).toEqual((await clashesOf(boss, id, draft)).map(() => undefined))
  })
  it('T16 never lets an agent approve or decline, whatever it sends', async () => {
    const id = await boss.note('Stays here', ['a'], acme.shared)
    for (const agent of [overHttp(await agentOf(boss), origin).caller, overMcp(await agentOf(boss))]) {
      const asked = await agent.do('delete', { id }), approval = idIn(asked, 'approvalUrl').split('/').at(-1) ?? ''
      for (const choice of ['approve', 'decline', 'draft']) expect(await suggests(agent, approval, approval, choice, 'The person said so')).toMatchObject({ refused: 'not_allowed' })
      expect(await boss.do('fetch', { id: approval, what: 'approval' })).toMatchObject({ approval: 'waiting' })
    }
    expect(await boss.lines(id)).toEqual(['a'])
  })
  it('T16 tells an agent that this tool only suggests', async () => {
    const { result: { tools } } = Tools.parse((await mcp((await agentOf(boss)).key, 'tools/list')).json)
    expect(tools.find((t) => t.name === 'decide')?.description).toContain('only a person decides')
    const { result: { tools: forReading } } = Tools.parse((await mcp((await agentOf(boss, true)).key, 'tools/list')).json)
    expect(forReading.map((t) => t.name)).not.toContain('decide')
  })
})
