import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { Schema, Struct } from 'effect'
import { giving } from '@office/core'
import { good, joins, listIn, whomOf, saying } from './test-office.ts'
import { agentsOffice, model, slide, type AgentsOffice, type WorkingAgent } from './working-agent.ts'

const Stale = giving({
  place: Schema.String,
  state: Schema.String,
  lastKnown: Schema.Unknown,
  now: Schema.optional(Schema.String),
  from: Schema.optional(Schema.String),
})
const moves = [{ edit: 'setCells', at: 'Sheet1!B3', values: [[330]] }]
describe('what leaves a file whose source has moved on', () => {
  let office: AgentsOffice, agent: WorkingAgent, source: string, deck: string
  beforeAll(async () => {
    office = await agentsOffice()
    agent = await office.agentFor(office.acme.boss)
    source = await agent.makes('spreadsheet', 'Model', model, { in: office.acme.shared })
    deck = await agent.makes('deck', 'Deck', slide(source), { in: office.acme.shared })
  }, 100_000)
  afterAll(async () => {
    await office.close()
  })
  const value = { state: 'changed', lastKnown: '13.74', now: '15.69' },
    staleIn = (reply: Parameters<typeof listIn>[0]) => listIn(reply, 'notCurrent', Stale)

  it('F11 L03 names the linked number that moved, with its old and new value, wherever it leaves', async () => {
    for (const format of ['pdf', 'office', 'png'] as const)
      expect(staleIn(await agent.does('download', { id: deck, format }))).toEqual([])
    await agent.edits(source, moves)
    for (const format of ['pdf', 'office', 'png'] as const)
      expect(staleIn(await agent.does('download', { id: deck, format })), format).toMatchObject([value])
    for (const what of ['content', 'outline', 'picture'] as const)
      expect(staleIn(await agent.does('fetch', { id: deck, what })), what).toMatchObject([value])
    expect(staleIn(await agent.does('fetch', { id: deck, what: 'content', place: 'Slide 1/Title 1' }))).toMatchObject([
      { ...value, from: saying('Sheet1!B9 in "Model"') },
    ])
    expect(
      listIn(
        await agent.does('fetch', { id: deck, what: 'trace', place: 'Slide 1' }),
        'sources',
        giving(Struct.map(Stale.schema.fields, Schema.optional)),
      ).map((s) => [s.state, s['value'], s.now]),
    ).toEqual([
      ['changed', '13.74', '15.69'],
      ['current', '142.00', undefined],
    ])
  }, 60_000)
  it('L04 brings a number up to date that was linked by the edit before it in the same call, in a file and in a new draft', async () => {
    const link = [
      { edit: 'linkTo', at: 'Sheet1!D1', artifact: source, address: 'Sheet1!B5' },
      { edit: 'updateLinks', links: 'all' },
    ]
    for (const more of [{}, { draft: 'new' }]) {
      const id = await agent.makes('spreadsheet', 'Linked', [{ edit: 'setCells', at: 'Sheet1!A1', values: [[1]] }])
      expect(await agent.edits(id, link, more)).toMatchObject({ status: 'done' })
    }
  }, 60_000)
  it('F11 T07 says in a search how many numbers of a file are known to be old, and counts those apart that nobody compared yet', async () => {
    const Hit = giving({
      id: Schema.String,
      notCurrent: Schema.optional(Schema.Finite),
      notCompared: Schema.optional(Schema.Finite),
    })
    const found = async () => {
      const hit = listIn(
        await agent.does('search', { query: 'Value per share net debt', type: 'deck' }),
        'results',
        Hit,
      ).find((r) => r.id === deck)
      return [hit?.notCurrent, hit?.notCompared]
    }
    await expect.poll(found, { timeout: 60_000 }).toEqual([1, undefined])
    agent.knows(deck, Number((await agent.reads(deck))['revision']))
    await agent.edits(deck, [{ edit: 'updateLinks', links: 'all' }])
    await expect.poll(found, { timeout: 60_000 }).toEqual([undefined, undefined])
    await office.its.place.database.ask(`update link set checked_to = checked_to - 1 where artifact_id = '${deck}'`)
    expect(await found()).toEqual([undefined, 2])
    await agent.edits(source, [{ edit: 'setCells', at: 'Sheet1!B3', values: [[340]] }])
    await expect.poll(found, { timeout: 60_000 }).toEqual([1, undefined])
  }, 170_000)
  it('T07 takes every place that an outline offers, also where numbers come from', async () => {
    const memo = await agent.makes('document', 'Memo', [
      {
        edit: 'insertBlocks',
        where: 'end',
        blocks: [{ paragraph: 'Value', named: 'Heading 1' }, { paragraph: 'It grew by 12%.' }],
      },
    ])
    for (const id of [source, deck, memo])
      for (const { place } of listIn(
        await agent.does('fetch', { id, what: 'outline' }),
        'outline',
        Schema.Struct({ place: Schema.String }),
      )) {
        for (const what of ['content', 'trace', 'comments', 'picture'] as const)
          expect(await agent.tries('fetch', { id, what, place }), `${what} of ${place}`).toMatchObject({ what })
      }
  }, 60_000)
  it('P04 tells a person who may not open the source that it cannot say, and gives neither the new number nor the name of the file', async () => {
    good(
      await office.acme.boss.approve(
        await office.acme.boss.send('share', {
          id: source,
          change: { kind: 'restrict', on: true },
          changeId: office.acme.boss.changeId(),
        }),
      ),
    )
    const eve = await office.agentFor(await joins(office.its.office, office.acme, 'eve'))
    good(
      await office.acme.boss.approve(
        await office.acme.boss.send('share', {
          id: deck,
          change: { kind: 'give', to: whomOf(office.acme, 'eve'), role: 'viewer' },
          changeId: office.acme.boss.changeId(),
        }),
      ),
    )
    for (const reply of [
      await eve.does('download', { id: deck, format: 'pdf' }),
      await eve.reads(deck),
      await eve.does('fetch', { id: deck, what: 'picture' }),
    ]) {
      expect(reply).toMatchObject({ notCheckable: 2 })
      expect(JSON.stringify({ ...reply, picture: '' })).not.toMatch(/16\.34|Model|Sheet1!B9/)
    }
    for (const one of listIn(
      await eve.does('search', { query: 'Value per share net debt', type: 'deck' }),
      'results',
      giving({ id: Schema.String }),
    ))
      expect(one).not.toHaveProperty('notCurrent')
  }, 60_000)
})
