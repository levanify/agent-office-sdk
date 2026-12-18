import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { z } from 'zod'
import { chooses, clashesOf, inReview, lineIn, openReviewing, type InReview, type Reviewing } from './in-review.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, emailOf, good, idIn, joins, listIn, saying, type Caller } from './test-office.ts'
import { overHttp } from './over-http.ts'

const Past = z.looseObject({ id: z.string(), via: z.string(), says: z.string(), decisions: z.array(z.looseObject({ place: z.string(), choice: z.string(), choices: z.array(z.string()), by: z.string(), via: z.string(), why: z.string().optional(), handedOverBy: z.string().optional() })).optional() })

describe('letting an agent decide one merge', () => {
  let here: Reviewing, boss: Caller, mia: Caller, agent: Caller
  beforeAll(async () => { here = await openReviewing(); ({ boss, mia } = here); agent = overMcp(await agentOf(boss), here.origin) }, 60_000)
  afterAll(() => here.close())
  const handsOver = (who: Caller, { draft }: InReview) => chooses(who, draft, draft, 'agent'), takesBack = (who: Caller, { draft }: InReview) => chooses(who, draft, draft, 'person')
  const review = (who: Caller, { id, draft }: InReview) => who.do('fetch', { id, what: 'draft', draft })
  const decidesAll = async (who: Caller, its: InReview, side: string, why: string): Promise<void> => {
    for (const { item, choice, choices } of await clashesOf(who, its.id, its.draft)) if (choice === undefined) expect(await chooses(who, its.draft, item, choices.includes(side) ? side : 'draft', why)).toMatchObject({ status: 'done' })
  }
  const merges = async (who: Caller, id: string) => listIn(await who.do('fetch', { id, what: 'history' }), 'changes', Past).filter((c) => c.via === 'merge')
  const leaves = async (name: string): Promise<void> => { good(await here.acme.boss.approve(await here.acme.boss.send('share', { id: here.acme.shared, change: { kind: 'remove', from: emailOf(here.acme, name) }, changeId: boss.changeId() }))) }

  it('T16 counts what an agent decides after a person has handed the review over, and history says who did what', async () => {
    const its = await inReview(here, 'Handed over')
    expect(await review(agent, its)).toMatchObject({ youMay: 'suggest' })
    expect(await handsOver(mia, its)).toMatchObject({ status: 'done' })
    expect(await review(agent, its)).toMatchObject({ youMay: 'decide', handedOver: { by: 'mia' } })
    await decidesAll(agent, its, 'draft', 'It matches the signed contract')
    expect(await boss.lines(its.id)).toEqual(['12', '20'])
    expect(lineIn(await clashesOf(mia, its.id, its.draft))).toMatchObject({ choice: 'draft', decidedBy: 'Claude, for boss', decidedVia: 'agent', decidedWhy: 'It matches the signed contract', handedOverBy: 'mia' })
    expect(await its.merge(agent)).toMatchObject({ status: 'merged' })
    expect(await boss.lines(its.id)).toEqual(['11', '20'])
    const [merged] = await merges(mia, its.id)
    expect(merged?.decisions?.length).toBe(its.items.length)
    for (const one of merged?.decisions ?? []) expect(one).toMatchObject({ choice: 'draft', by: 'Claude, for boss', via: 'agent', why: 'It matches the signed contract', handedOverBy: 'mia' })
    expect(await boss.do('undo', { of: [merged?.id] })).toMatchObject({ status: 'done' })
    expect(await boss.lines(its.id)).toEqual(['12', '20'])
  })
  it('T16 writes into the history what people decided themselves', async () => {
    const its = await inReview(here, 'By hand')
    for (const { item } of its.items) good(await chooses(mia, its.draft, item, 'draft'))
    good(await its.merge())
    const [merged] = await merges(boss, its.id)
    expect(merged?.decisions?.map(({ by, via, why, handedOverBy }) => ({ by, via, why, handedOverBy }))).toEqual(its.items.map(() => ({ by: 'mia', via: 'web', why: undefined, handedOverBy: undefined })))
  })
  it('T16 lets no agent decide without a handover, or hand over or take back itself', async () => {
    const its = await inReview(here, 'Not handed over')
    for (const who of [agent, await here.agent(boss), await here.agent(mia)]) {
      expect(await handsOver(who, its)).toMatchObject({ refused: 'not_allowed' })
      expect(await chooses(who, its.draft, its.line, 'draft', 'I am sure')).toMatchObject({ status: 'suggested' })
      expect(await chooses(who, its.draft, its.line, 'agent', 'I am sure')).toMatchObject({ refused: 'invalid' })
    }
    expect((await clashesOf(mia, its.id, its.draft)).map((i) => i.choice)).toEqual(its.items.map(() => undefined))
    good(await handsOver(mia, its))
    expect(await takesBack(agent, its)).toMatchObject({ refused: 'not_allowed' })
    expect(await review(agent, its)).toMatchObject({ youMay: 'decide' })
  })
  it('T16 takes a handover only from somebody who may edit every file of the draft', async () => {
    const its = await inReview(here, 'Editors only'), vic = overHttp(await joins(here.office, here.acme, 'vic', 'viewer'), here.origin).caller, cora = overHttp(await joins(here.office, here.acme, 'cora', 'commenter'), here.origin).caller
    for (const who of [vic, cora]) expect(await handsOver(who, its)).toMatchObject({ refused: 'not_found' })
    const own = await boss.note('Only for boss', [1], undefined)
    good(await boss.tryEdit(own, [{ edit: 'setLine', at: 'L1', to: { number: 2 } }], { draft: its.draft, baseRevision: 0 }))
    expect(await its.merge()).toMatchObject({ status: 'needs_review' })
    expect(await handsOver(mia, its)).toMatchObject({ refused: 'not_allowed' })
    expect(await review(agent, its)).toMatchObject({ youMay: 'suggest' })
  })
  it('T16 keeps the handover when the numbers change, and has every clash decided anew', async () => {
    const its = await inReview(here, 'New numbers')
    good(await handsOver(boss, its))
    await decidesAll(agent, its, 'draft', 'First look')
    await mia.edit(its.id, [{ edit: 'setLine', at: 'L1', to: { number: 13 } }])
    expect(await its.merge(agent)).toMatchObject({ status: 'needs_review' })
    expect(await chooses(agent, its.draft, its.line, 'draft', 'Old')).toMatchObject({ refused: 'changed_since' })
    expect((await clashesOf(agent, its.id, its.draft)).map((i) => i.choice)).not.toContain('draft')
    expect(await review(agent, its)).toMatchObject({ youMay: 'decide', handedOver: { by: 'boss' } })
    await decidesAll(agent, its, 'main', 'Second look')
    expect(await its.merge(agent)).toMatchObject({ status: 'closed' })
    expect(await boss.lines(its.id)).toEqual(['13', '20'])
  })
  it('T16 ends the handover when somebody changes the draft itself', async () => {
    const its = await inReview(here, 'A third value')
    good(await handsOver(mia, its))
    good(await agent.tryEdit(its.id, [{ edit: 'setLine', at: 'L1', to: { number: 99 } }], { draft: its.draft, baseRevision: 1 }))
    expect(await its.merge(agent)).toMatchObject({ status: 'needs_review' })
    expect(await review(agent, its)).toMatchObject({ youMay: 'suggest' })
    expect(await chooses(agent, its.draft, lineIn(await clashesOf(agent, its.id, its.draft)).item, 'draft', 'Mine')).toMatchObject({ status: 'suggested' })
    expect(await its.merge(agent)).toMatchObject({ status: 'needs_review' })
  })
  it('T16 hands over one merge, and no other one, and nothing that waits for a yes', async () => {
    const its = await inReview(here, 'This one'), other = await inReview(here, 'Not this one')
    good(await handsOver(mia, its))
    expect(await chooses(agent, other.draft, other.line, 'draft', 'Same author')).toMatchObject({ status: 'suggested' })
    expect(await chooses(agent, its.draft, other.line, 'draft', 'Same author')).toMatchObject({ refused: 'changed_since' })
    const approval = idIn(await agent.do('delete', { id: its.id }), 'approvalUrl').split('/').at(-1) ?? ''
    for (const choice of ['approve', 'agent']) expect(await chooses(agent, approval, approval, choice, 'It was handed over')).toMatchObject({ refused: 'not_allowed' })
    expect(await chooses(boss, approval, approval, 'agent')).toMatchObject({ refused: 'invalid' })
    await decidesAll(agent, its, 'draft', 'Right')
    good(await its.merge())
    expect(await handsOver(mia, its)).toMatchObject({ refused: 'invalid' })
    expect(await chooses(agent, its.draft, its.line, 'main', 'Once more')).toMatchObject({ refused: 'invalid' })
    good(await boss.send('merge', { id: other.id, draft: other.draft, baseRevision: 1, close: true, changeId: boss.changeId() }))
    expect(await handsOver(boss, other)).toMatchObject({ refused: 'invalid' })
  })
  it('T16 lets a person take it back, and change what the agent decided', async () => {
    const its = await inReview(here, 'Taken back')
    good(await handsOver(mia, its))
    good(await chooses(agent, its.draft, its.line, 'draft', 'Signed'))
    expect(await takesBack(boss, its)).toMatchObject({ status: 'done' })
    expect(await review(agent, its)).toMatchObject({ youMay: 'suggest' })
    expect(await review(mia, its)).not.toHaveProperty('handedOver')
    for (const { item } of its.items) if (item !== its.line) expect(await chooses(agent, its.draft, item, 'draft', 'Late')).toMatchObject({ status: 'suggested' })
    for (const { item } of its.items) good(await chooses(mia, its.draft, item, item === its.line ? 'main' : 'draft'))
    const line = lineIn(await clashesOf(boss, its.id, its.draft))
    expect(line).toMatchObject({ choice: 'main', decidedBy: 'mia', decidedVia: 'web' })
    expect([line.decidedWhy, line.handedOverBy]).toEqual([undefined, undefined])
    good(await handsOver(mia, its))
    expect(await chooses(agent, its.draft, its.line, 'draft', 'No')).toMatchObject({ refused: 'invalid' })
    good(await its.merge())
    expect(await boss.lines(its.id)).toEqual(['12', '20'])
  })
  it('T16 leaves a place with the person when the agent cannot tell, and wants a reason for everything', async () => {
    const its = await inReview(here, 'Cannot tell')
    good(await handsOver(mia, its))
    for (const why of [undefined, ' ']) expect(await chooses(agent, its.draft, its.line, 'draft', why)).toMatchObject({ refused: 'invalid' })
    expect(await chooses(agent, its.draft, its.line, '15', 'In between')).toMatchObject({ refused: 'invalid' })
    expect(await chooses(agent, its.draft, its.line, 'cannot_tell', 'Neither has a source')).toMatchObject({ status: 'suggested', reviewUrl: saying(`/review/${its.id}`) })
    expect(await chooses(agent, its.draft, its.line, 'draft', 'On second thoughts')).toMatchObject({ refused: 'not_allowed' })
    const line = lineIn(await clashesOf(mia, its.id, its.draft))
    expect(line).toMatchObject({ suggests: 'cannot_tell', suggestsWhy: 'Neither has a source', suggestedBy: 'Claude, for boss' })
    expect(line.choice).toBeUndefined()
    for (const { item } of its.items) if (item !== its.line) await chooses(agent, its.draft, item, 'draft', 'Fine')
    expect(await its.merge(agent)).toMatchObject({ status: 'needs_review' })
    good(await chooses(mia, its.draft, its.line, 'draft'))
    expect(await its.merge(agent)).toMatchObject({ status: 'merged' })
    expect((await merges(boss, its.id))[0]?.decisions?.find((d) => d.place === line.place)).toMatchObject({ by: 'mia', via: 'web' })
  })
  it('T16 stops with the access of the person who handed over, or for whom the agent acts', async () => {
    const gil = overHttp(await joins(here.office, here.acme, 'gil', 'editor'), here.origin).caller, its = await inReview(here, 'Lost access'), agentOfGil = await here.agent(gil)
    good(await handsOver(gil, its))
    expect(await review(agentOfGil, its)).toMatchObject({ youMay: 'decide' })
    await leaves('gil')
    expect(await chooses(agentOfGil, its.draft, its.line, 'draft', 'Still here')).toMatchObject({ refused: 'not_found' })
    expect(await review(agent, its)).toMatchObject({ youMay: 'suggest' })
    expect(await chooses(agent, its.draft, its.line, 'draft', 'Still here')).toMatchObject({ status: 'suggested' })
  })
  it('T16 keeps the first of two agents that decide at once, and answers a repeated call the same', async () => {
    for (let turn = 0; turn < 5; turn++) {
      const its = await inReview(here, `At once ${turn}`), others = [agent, await here.agent(mia)]
      good(await handsOver(mia, its))
      const told = await Promise.all(others.map((who, at) => chooses(who, its.draft, its.line, at === 0 ? 'draft' : 'main', `I am ${at}`))), first = told.findIndex((t) => 'status' in t)
      expect(new Set(told.map((t) => ('status' in t ? t['status'] : t.refused)))).toEqual(new Set(['done', 'invalid']))
      expect(lineIn(await clashesOf(mia, its.id, its.draft))).toMatchObject({ choice: first === 0 ? 'draft' : 'main', decidedWhy: `I am ${first}` })
    }
    const its = await inReview(here, 'Twice'), changeId = agent.changeId(), call = () => agent.send('decide', { id: its.draft, decisions: [{ item: its.line, choice: 'draft', why: 'Once' }], changeId })
    good(await handsOver(mia, its))
    expect(await call()).toMatchObject({ status: 'done' })
    expect(await call()).toMatchObject({ status: 'done' })
  })
  it('T16 reads the open places with one call from the address of the review', async () => {
    const its = await inReview(here, 'From the chat'), told = await its.merge(), address = idIn(good(told), 'reviewUrl')
    for (const who of [agent, mia]) expect(await who.do('fetch', { id: address })).toMatchObject({ id: its.id, what: 'draft', draft: its.draft, youMay: who === mia ? 'decide' : 'suggest', clashes: its.items.map(({ item }) => ({ item })) })
    expect(await agent.send('fetch', { id: address.replace(here.origin, 'https://example.test') })).toMatchObject({ refused: 'not_found' })
    expect(await agent.do('fetch', { id: `${here.origin}/files/${its.id}` })).toMatchObject({ id: its.id, what: 'outline' })
  })
  it('T16 says in which other files of the draft something is open', async () => {
    const its = await inReview(here, 'First file'), second = await inReview(here, 'Second file')
    good(await boss.tryEdit(second.id, [{ edit: 'setLine', at: 'L2', to: { number: 21 } }], { draft: its.draft, baseRevision: 0 }))
    await mia.edit(second.id, [{ edit: 'setLine', at: 'L2', to: { number: 22 } }])
    expect(await its.merge()).toMatchObject({ status: 'needs_review' })
    expect(await review(agent, its)).toMatchObject({ alsoIn: [{ id: second.id, title: 'Second file' }] })
  })
})
