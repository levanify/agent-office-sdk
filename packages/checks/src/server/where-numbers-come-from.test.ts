import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { Schema } from 'effect'
import { giving } from '@office/core'
import { idIn, listIn } from './test-office.ts'
import { agentsOffice, model, type AgentsOffice, type WorkingAgent } from './working-agent.ts'

const Step = giving({
    place: Schema.String,
    from: Schema.String,
    value: Schema.optional(Schema.String),
    state: Schema.optional(Schema.String),
  }),
  web = 'https://example.com/report'
describe('where the numbers of a file come from', () => {
  let office: AgentsOffice, agent: WorkingAgent, source: string
  beforeAll(async () => {
    office = await agentsOffice()
    agent = await office.agentFor(office.acme.boss)
    source = await agent.makes('spreadsheet', 'Model', model, { in: office.acme.shared })
  }, 100_000)
  afterAll(async () => {
    await office.close()
  })
  const traced = async (id: string, more: Readonly<Record<string, unknown>> = {}) =>
    listIn(await agent.does('fetch', { id, what: 'trace', ...more }), 'sources', Step).map((s) => [
      s.place,
      s.value,
      s.state,
    ])

  it('L05 binds an incomplete trace to the inspected revision and the requested filter', async () => {
    const boss = office.acme.boss,
      id = await (
        await office.agentFor(boss)
      ).makes('spreadsheet', 'Trace pages', [{ edit: 'setCells', at: 'Sheet1!A1', values: [[1], [2], [3]] }])
    const ask = { id, what: 'trace', place: 'Sheet1!A1:A3', limit: 1 },
      page = await boss.do('fetch', ask)
    expect(page).toMatchObject({ complete: false, stopped: 'page_limit', sources: [{ place: 'Sheet1!A1' }] })
    const after = idIn(page, 'next')
    expect(await boss.do('fetch', { ...ask, after })).toMatchObject({ sources: [{ place: 'Sheet1!A2' }] })
    expect(await boss.send('fetch', { ...ask, only: 'cited', after })).toMatchObject({ refused: 'changed_since' })
    await boss.edit(id, [{ edit: 'setCells', at: 'Sheet1!A3', values: [[4]] }])
    expect(await boss.send('fetch', { ...ask, after })).toMatchObject({ refused: 'changed_since' })
  })
  it('L05 L06 says it the same way in spreadsheets, decks and documents, in the order of the file, and lists only the unsourced ones when asked', async () => {
    const book = await agent.makes('spreadsheet', 'Book', [
      {
        edit: 'setCells',
        at: 'Sheet1!A1',
        values: [
          ['Net debt', null],
          ['Tax', 0.21],
          ['Growth', 0.12],
          ['Half', '=B3/2'],
        ],
      },
      { edit: 'linkTo', at: 'Sheet1!B1', artifact: source, address: 'Sheet1!B5' },
      { edit: 'citeSource', at: 'Sheet1!B2', web },
    ])
    const deck = await agent.makes('deck', 'Deck', [
      { edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'Net debt DEBT' },
      { edit: 'linkTo', at: 'Slide 1/Title 1', part: { find: 'DEBT' }, artifact: source, address: 'Sheet1!B5' },
      { edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'Tax 21%' },
      { edit: 'citeSource', at: 'Slide 2/Title 1', web },
      { edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'Growth 12%' },
    ])
    const memo = await agent.makes('document', 'Memo', [
      {
        edit: 'insertBlocks',
        where: 'end',
        blocks: [{ paragraph: 'Net debt DEBT' }, { paragraph: 'Tax 21%' }, { paragraph: 'Growth 12%' }],
      },
      { edit: 'linkTo', at: 'paragraph 1', part: { find: 'DEBT' }, artifact: source, address: 'Sheet1!B5' },
      { edit: 'citeSource', at: 'paragraph 2 "21%"', web },
    ])
    expect(await traced(book)).toEqual([
      ['Sheet1!B1', '142.00', 'current'],
      ['Sheet1!B2', '0.21', 'cited'],
      ['Sheet1!B3', '0.12', 'no_source'],
      ['Sheet1!B4', '2', 'no_source'],
    ])
    expect(await traced(deck)).toEqual([
      ['Slide 1/Title 1/link 1', '142.00', 'current'],
      ['Slide 2/Title 1', '21%', 'cited'],
      ['Slide 3/Title 1', '12%', 'no_source'],
    ])
    expect(await traced(memo)).toEqual([
      ['paragraph 1/link 1', '142.00', 'current'],
      ['paragraph 2 "21%"', '21%', 'cited'],
      ['paragraph 3', '12%', 'no_source'],
    ])
    for (const [id, open] of [
      [book, ['Sheet1!B3', 'Sheet1!B4']],
      [deck, ['Slide 3/Title 1']],
      [memo, ['paragraph 3']],
    ] as const)
      expect((await traced(id, { only: 'no_source' })).map(([place]) => place)).toEqual(open)
    expect(await traced(book, { place: 'Sheet1!B4' })).toEqual([
      ['Sheet1!B4', '0.06', 'calculated'],
      ['Sheet1!B4', undefined, 'no_source'],
      ['Sheet1!B3', '0.12', 'no_source'],
    ])
  }, 60_000)
})
