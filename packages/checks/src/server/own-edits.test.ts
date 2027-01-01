import { afterAll, beforeAll, beforeEach, describe, expect, it } from 'vitest'
import { Schema } from 'effect'
import { giving } from '@office/core'
import { good, idIn, listIn, saying } from './test-office.ts'
import { agentsOffice, Changed, model, slide, type AgentsOffice, type WorkingAgent } from './working-agent.ts'

const cells = (at: string, value: unknown) => ({ edit: 'setCells', at: `Sheet1!${at}`, values: [[value]] }),
  Also = Schema.Struct({ id: Schema.String, place: Schema.String })
const File = giving({ id: Schema.String, title: Schema.String, revision: Schema.Int, numbers: Schema.Int }),
  Dependents = Schema.Struct({ files: Schema.Array(File), todo: Schema.String })
describe('what an agent knows of its own edits', () => {
  let office: AgentsOffice, agent: WorkingAgent, other: WorkingAgent, source: string
  const placesOf = (reply: Parameters<typeof listIn>[0]) => listIn(reply, 'changes', Changed)
  beforeAll(async () => {
    office = await agentsOffice()
  }, 100_000)
  afterAll(async () => {
    await office.close()
  })
  beforeEach(async () => {
    agent = await office.agentFor(office.acme.boss)
    other = await office.agentFor(office.acme.boss)
    source = await (
      await office.agentFor(office.acme.boss)
    ).makes('spreadsheet', 'Model', model, { in: office.acme.shared })
    for (const one of [agent, other]) {
      one.knows(source, 1)
      one.knows(source, Number((await one.reads(source, 'Sheet1!A1:C9'))['revision']))
    }
  }, 60_000)

  it('T03 E02 goes on after its own edits, in this file and in another, though they moved results that it had read', async () => {
    const first = await agent.edits(source, [cells('B3', 330)]),
      second = await agent.edits(source, [cells('B3', 360), cells('B4', 0.25)])
    expect(placesOf(first).map((c) => [c.place, c.was, c.now?.shown])).toEqual([
      ['Sheet1!B9', '13.74', '15.69'],
      ['Sheet1!B7', '338.00', '386.00'],
      ['Sheet1!B6', '60.00', '66.00'],
      ['Sheet1!B3', undefined, undefined],
    ])
    expect(second).toMatchObject({ alsoChanged: [], moved: 3 })
    expect(idIn({ id: await agent.makes('deck', 'Deck', slide(source)) })).toMatch(/^a_/)
    expect(agent.said.refusals).toBe(0)
  }, 60_000)
  it('T03 still refuses when it names the reply that it read before its own edit', async () => {
    const { seen } = agent.said
    await agent.edits(source, [cells('B3', 330)])
    expect(await agent.triesEdits(source, [cells('C9', 'See above')], { reliedOn: [seen] })).toMatchObject({
      refused: 'changed_since',
      message: saying('through your own edits'),
    })
  }, 60_000)
  it('T03 T21 goes on after its own edit, though it read the same places several times at once before', async () => {
    const { request, seen } = agent.said,
      at = { request, seen: [seen] }
    for (const what of ['content', 'picture', 'object'])
      await agent.does('fetch', { id: source, what, place: 'Sheet1!A1:C9', ...at })
    await agent.does('fetch', { id: source, what: 'content', place: 'Sheet1!A1:C9', ...at })
    await agent.edits(source, [cells('B3', 330)])
    await agent.edits(source, [cells('B4', 0.25)])
    await agent.reads(source, 'Sheet1!A1:C9')
    await agent.edits(source, [cells('C9', 'Per share')])
    expect(agent.said.refusals).toBe(0)
    await other.does('fetch', { id: source, what: 'content', place: 'Sheet1!A1:C9' })
    await other.edits(source, [cells('B5', 120)])
    expect(await agent.triesEdits(source, [cells('C8', 'Fully diluted')])).toMatchObject({ refused: 'changed_since' })
  }, 60_000)
  it('T03 refuses what another request of the same person changed, with every place, who it was and what it did', async () => {
    await other.edits(source, [cells('B3', 330), cells('C5', 'Checked')])
    const refused = await agent.triesEdits(source, [cells('B4', 0.3)])
    expect(refused).toMatchObject({ refused: 'changed_since' })
    expect(refused['message']).toMatch(
      /Sheet1!B3, Sheet1!C5, .*Sheet1!B9 in "Model" .* changed since you read them: boss in version \d+ \(setCells Sheet1!B3, Sheet1!C5\)/,
    )
    await agent.reads(source, 'Sheet1!A1:C9')
    good(await agent.triesEdits(source, [cells('B4', 0.3)]))
  }, 60_000)
  it('E03 refuses to write over two changes of another agent, and names both places at once', async () => {
    const none = await agent.does('search', { query: 'Model' })
    await other.edits(source, [cells('B3', 330)])
    await other.edits(source, [cells('B5', 120)])
    const refused = await agent.triesEdits(source, [cells('B3', 310), cells('B5', 100)], {
      reliedOn: [idIn(none, 'seen')],
    })
    expect(refused).toMatchObject({ refused: 'changed_since' })
    for (const part of ['Sheet1!B3', 'Sheet1!B5']) expect(refused['message']).toContain(part)
  }, 60_000)
  it('T03 T04 lists in alsoChanged only what others changed, each place once', async () => {
    const none = await agent.does('search', { query: 'Model' })
    await agent.reads(source, 'Sheet1!B5')
    await agent.edits(source, [cells('B3', 330)])
    await other.reads(source, 'Sheet1!A1:C9')
    await other.edits(source, [cells('B5', 120)])
    const reply = good(await agent.triesEdits(source, [cells('C9', 'Per share')], { reliedOn: [idIn(none, 'seen')] })),
      also = listIn(reply, 'alsoChanged', Also).map((a) => a.place)
    expect(also).toContain('Sheet1!B5')
    expect(new Set(also).size).toBe(also.length)
    expect(also).not.toContain('Sheet1!B3')
  }, 60_000)
  it('T03 T21 does not let an agent act on results whose reply never arrived, while what it wrote itself stays known', async () => {
    const { request, seen } = agent.said,
      behind = { request, seen: [seen] }
    await agent.edits(source, [cells('C9', 'Per share')])
    const at = Number((await agent.edits(source, [cells('C8', 'Fully diluted')]))['revision'])
    good(
      await agent.tries('edit', {
        id: source,
        baseRevision: at,
        edits: [cells('C7', 'Eight times profit')],
        ...behind,
      }),
    )
    const moved = Number((await agent.edits(source, [cells('B3', 330)]))['revision'])
    expect(
      await agent.tries('edit', { id: source, baseRevision: moved, edits: [cells('C6', '386 in all')], ...behind }),
    ).toMatchObject({ refused: 'changed_since', message: saying('twice') })
  }, 60_000)
  it('L03 L04 names the files whose numbers moved, and one call brings a file up to date and tells only what is different', async () => {
    const deck = await agent.makes('deck', 'Deck', slide(source), { in: office.acme.shared })
    expect((await agent.edits(source, [cells('C9', 'Per share')]))['dependents']).toBeUndefined()
    const moved = await agent.edits(source, [cells('B3', 330)]),
      {
        files: [its],
        todo,
      } = Schema.decodeUnknownSync(Dependents)(moved['dependents'])
    expect(its).toMatchObject({ id: deck, title: 'Deck', numbers: 1 })
    expect(todo).toContain('updateLinks')
    const updated = await agent.does('edit', {
      id: deck,
      baseRevision: its?.revision,
      edits: [{ edit: 'updateLinks', links: 'all' }],
    })
    expect(updated['moved']).toBeUndefined()
    expect(placesOf(updated).map((c) => [c.was, c.text])).toEqual([['13.74', '15.69']])
    for (const action of ['undo', 'restore'] as const) {
      const back =
        action === 'undo'
          ? { of: [idIn(moved, 'change')] }
          : { id: source, revision: Number(moved['revision']), baseRevision: Number(moved['revision']) + 1 }
      const reply = await agent.does(action, back)
      expect(placesOf(reply).map((c) => [c.place, c.was])).toContainEqual([
        'Sheet1!B9',
        action === 'undo' ? '15.69' : '13.74',
      ])
      expect(Schema.decodeUnknownSync(Dependents)(reply['dependents']).files).toMatchObject([{ id: deck, numbers: 1 }])
      if (action === 'undo')
        await agent.does('edit', {
          id: deck,
          baseRevision: Number(updated['revision']),
          edits: [{ edit: 'updateLinks', links: 'all' }],
        })
    }
  }, 60_000)
})
