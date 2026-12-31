import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { Schema } from 'effect'
import { chooses, clashesOf, inReview, openReviewing, type Reviewing } from './in-review.ts'
import { overHttp } from './over-http.ts'
import { askMcp, overMcp } from './over-mcp.ts'
import { agentOf, company, good, idIn, joins, saying, type Caller } from './test-office.ts'

const Tools = Schema.Struct({
  result: Schema.Struct({ tools: Schema.Array(Schema.Struct({ name: Schema.String, description: Schema.String })) }),
})

describe('what an agent suggests in a review', () => {
  let here: Reviewing, boss: Caller, mia: Caller, origin: string
  beforeAll(async () => {
    here = await openReviewing()
    ;({ boss, mia, origin } = here)
  }, 60_000)
  afterAll(() => here.close())

  it('T16 keeps what an agent suggests over HTTP or MCP, with its reason, and a person takes it', async () => {
    for (const agent of [overHttp(await agentOf(boss), origin).caller, overMcp(await agentOf(boss), origin)]) {
      const { id, draft, line, merge, items } = await inReview(here, 'Suggested')
      expect(await chooses(agent, draft, line, 'draft', 'It matches the signed contract')).toMatchObject({
        status: 'suggested',
        reviewUrl: saying(`/review/${id}`),
      })
      for (const { item } of items)
        if (item !== line) expect(await chooses(agent, draft, item, 'draft')).toMatchObject({ status: 'suggested' })
      const shown = await clashesOf(mia, id, draft),
        its = shown.find((i) => i.item === line)
      expect(its).toMatchObject({
        suggests: 'draft',
        suggestsWhy: 'It matches the signed contract',
        suggestedBy: 'Claude, for boss',
      })
      expect(shown.map((i) => i.choice)).toEqual(shown.map(() => undefined))
      expect(await merge()).toMatchObject({ status: 'needs_review' })
      expect((await clashesOf(mia, id, draft)).map((i) => i.suggests)).toEqual(shown.map(() => 'draft'))
      expect(await boss.lines(id)).toEqual(['12', '20'])
      for (const { item, suggests: side = '' } of shown)
        await mia.do('decide', { id: draft, decisions: [{ item, choice: side }] })
      expect(await merge()).toMatchObject({ status: 'merged' })
      expect(await boss.lines(id)).toEqual(['11', '20'])
    }
  })
  it('T16 drops a suggestion when the numbers that it was about change', async () => {
    const agent = overMcp(await agentOf(boss), origin),
      { id, draft, line, merge } = await inReview(here, 'Moved on')
    good(await chooses(agent, draft, line, 'main', 'Newer'))
    await mia.edit(id, [{ edit: 'setLine', at: 'L1', to: { number: 13 } }])
    await merge()
    expect((await clashesOf(boss, id, draft)).map((i) => [i.suggests, i.suggestsWhy])).toEqual(
      (await clashesOf(boss, id, draft)).map(() => [undefined, undefined]),
    )
    expect(await chooses(agent, draft, line, 'main')).toMatchObject({ refused: 'changed_since' })
  })
  it('T16 lets an agent change its suggestion, and not what a person has decided', async () => {
    const agent = overMcp(await agentOf(boss), origin),
      { id, draft, line } = await inReview(here, 'Second thoughts')
    good(await chooses(agent, draft, line, 'main', 'First'))
    good(await chooses(agent, draft, line, 'draft'))
    const now = (await clashesOf(mia, id, draft)).find((i) => i.item === line)
    expect([now?.suggests, now?.suggestsWhy]).toEqual(['draft', undefined])
    expect(await chooses(agent, draft, line, 'merged')).toMatchObject({ refused: 'invalid' })
    await mia.do('decide', { id: draft, decisions: [{ item: line, choice: 'main' }] })
    expect(await chooses(agent, draft, line, 'draft')).toMatchObject({ refused: 'invalid' })
    expect((await clashesOf(mia, id, draft)).find((i) => i.item === line)?.choice).toBe('main')
  })
  it('T16 takes no suggestion from an agent that may not open the draft, or only reads', async () => {
    const { id, draft, line } = await inReview(here, 'Not for all'),
      vic = await joins(here.office, here.acme, 'vic', 'viewer'),
      other = await company(here.office, 'rival')
    for (const who of [vic, other.boss])
      for (const agent of [overHttp(await agentOf(who), origin).caller, overMcp(await agentOf(who), origin)])
        expect(await chooses(agent, draft, line, 'draft')).toMatchObject({ refused: 'not_found' })
    expect(await chooses(overHttp(await agentOf(boss, true), origin).caller, draft, line, 'draft')).toMatchObject({
      refused: 'not_allowed',
    })
    expect((await clashesOf(boss, id, draft)).map((i) => i.suggests)).toEqual(
      (await clashesOf(boss, id, draft)).map(() => undefined),
    )
  })
  it('K05 T16 never lets an agent approve or decline, whatever it sends', async () => {
    const id = await boss.note('Stays here', ['a'], here.acme.shared)
    for (const agent of [overHttp(await agentOf(boss), origin).caller, overMcp(await agentOf(boss), origin)]) {
      const asked = await agent.do('delete', { id }),
        approval = idIn(asked, 'approvalUrl').split('/').at(-1) ?? ''
      for (const choice of ['approve', 'decline', 'draft'])
        expect(await chooses(agent, approval, approval, choice, 'The person said so')).toMatchObject({
          refused: 'not_allowed',
        })
      expect(await boss.do('fetch', { id: approval, what: 'approval' })).toMatchObject({ approval: 'waiting' })
    }
    expect(await boss.lines(id)).toEqual(['a'])
  })
  it('T16 tells an agent that this tool only suggests', async () => {
    const {
      result: { tools },
    } = Schema.decodeUnknownSync(Tools)((await askMcp(origin, (await agentOf(boss)).key, 'tools/list')).json)
    expect(tools.find((t) => t.name === 'decide')?.description).toContain('only a person decides')
    const {
      result: { tools: forReading },
    } = Schema.decodeUnknownSync(Tools)((await askMcp(origin, (await agentOf(boss, true)).key, 'tools/list')).json)
    expect(forReading.map((t) => t.name)).not.toContain('decide')
  })
})
