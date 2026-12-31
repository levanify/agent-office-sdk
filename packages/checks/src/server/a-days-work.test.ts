import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { Schema } from 'effect'
import { giving } from '@office/core'
import { idIn, listIn, numberIn } from './test-office.ts'
import { agentsOffice, Changed, revisionOf, type AgentsOffice, type WorkingAgent } from './working-agent.ts'

const Dependents = Schema.Struct({ files: Schema.Array(giving({ id: Schema.String, title: Schema.String })) }),
  Source = giving({ place: Schema.String, value: Schema.optional(Schema.String) })
const inputs = [
  ['Norrland AB, SEK million', null, null],
  ['Assumption', '2026', 'Why'],
  ['Revenue 2025', 284.5, null],
  ['Growth', 0.08, null],
  ['EBITDA margin', 0.21, null],
  ['Net debt', 142, null],
  ['Multiple', 8.5, null],
  ['Shares, million', 24.6, null],
]
const results = [
  ['Valuation, SEK million', '2026'],
  ['Revenue', '=Sheet1!B3*(1+Sheet1!B4)'],
  ['EBITDA', '=B2*Sheet1!B5'],
  ['Enterprise value', '=B3*Sheet1!B7'],
  ['Equity value', '=B4-Sheet1!B6'],
  ['Value per share, SEK', '=B5/Sheet1!B8'],
]
describe('a small piece of work from beginning to end, by an agent over MCP', () => {
  let office: AgentsOffice, agent: WorkingAgent
  beforeAll(async () => {
    office = await agentsOffice()
    agent = await office.agentFor(office.acme.boss)
  }, 100_000)
  afterAll(async () => {
    await office.close()
  })

  it('T01 T04 T18 F11 builds a model, a deck and a memo, changes an input, updates both, drafts and downloads, without a refusal', async () => {
    const web = 'https://example.com/annual-report-2025',
      cited = ['B3', 'B4', 'B5', 'B6', 'B7', 'B8'].map((at) => ({ edit: 'citeSource', at: `Sheet1!${at}`, web }))
    const book = idIn(await agent.does('create', { type: 'spreadsheet', title: 'Norrland model' }))
    await agent.does('fetch', { id: book, what: 'edits', place: 'setCells setStyle addSheet citeSource setSize' })
    const built = await agent.edits(book, [
      { edit: 'setCells', at: 'Sheet1!A1', values: inputs },
      { edit: 'addSheet', name: 'Value', as: 'value' },
      { edit: 'setCells', at: 'Value!A1', values: results },
      { edit: 'setStyle', range: 'Sheet1!B4:B5', numberFormat: '0.0%' },
      { edit: 'setStyle', range: 'Value!B2:B6', numberFormat: '#,##0.00' },
      ...cited,
    ])
    expect(built['errors']).toEqual([])
    const value = (await agent.reads(book, 'Value!A1:B6'))['cells']
    expect(JSON.stringify(value)).toContain('"shown":"16.52"')

    const deck = idIn(await agent.does('create', { type: 'deck', title: 'Norrland for the board' }))
    await agent.does('fetch', { id: deck, what: 'edits', place: 'addSlide linkTo addTable setText' })
    const linked = (at: string, find: string, address: string) => ({
      edit: 'linkTo',
      at,
      part: { find },
      artifact: book,
      address,
    })
    await agent.edits(deck, [
      { edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'Norrland is worth XX SEK per share' },
      linked('Slide 1/Title 1', 'XX', 'Value!B6'),
      { edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'EBITDA of YY on revenue of ZZ, SEK million' },
      linked('Slide 2/Title 1', 'YY', 'Value!B3'),
      linked('Slide 2/Title 1', 'ZZ', 'Value!B2'),
    ])
    const memo = idIn(await agent.does('create', { type: 'document', title: 'Norrland memo' }))
    await agent.does('fetch', { id: memo, what: 'edits', place: 'insertBlocks linkTo addFootnote' })
    await agent.edits(memo, [
      {
        edit: 'insertBlocks',
        where: 'end',
        blocks: [
          { paragraph: 'Recommendation', named: 'Heading 1' },
          { paragraph: 'We value Norrland at XX SEK per share, with net debt of DD SEK million.' },
        ],
      },
      linked('paragraph 2', 'XX', 'Value!B6'),
      linked('paragraph 2', 'DD', 'Sheet1!B6'),
      { edit: 'addFootnote', at: 'paragraph 2', behind: 'SEK million', text: 'Unaudited.' },
    ])

    const moved = await agent.edits(book, [
      { edit: 'setCells', at: 'Sheet1!B6', values: [[158]] },
      { edit: 'citeSource', at: 'Sheet1!B6', web: 'https://example.com/q1-2026' },
    ])
    expect(
      listIn(moved, 'changes', Changed)
        .slice(0, 2)
        .map((c) => [c.place, c.was, c.now?.shown]),
    ).toEqual([
      ['Value!B5', '406.46', '390.46'],
      ['Value!B6', '16.52', '15.87'],
    ])
    const { files } = Schema.decodeUnknownSync(Dependents)(moved['dependents'])
    expect(files.map((f) => f.title).sort()).toEqual(['Norrland for the board', 'Norrland memo'])
    expect(listIn(await agent.does('download', { id: deck, format: 'office' }), 'notCurrent', Source)).toHaveLength(1)
    for (const { id, title } of files) {
      const reply = await agent.edits(id, [{ edit: 'updateLinks', links: 'all' }])
      expect(
        listIn(reply, 'changes', Changed).map((c) => [c.was, c.text]),
        title,
      ).toEqual(
        id === deck
          ? [['16.52', '15.87']]
          : expect.arrayContaining([
              ['16.52', '15.87'],
              ['142', '158'],
            ]),
      )
    }
    for (const id of [deck, memo])
      expect((await agent.does('download', { id, format: 'office' }))['notCurrent']).toEqual([])

    const draft = idIn(
      await agent.edits(
        deck,
        [{ edit: 'setText', at: 'Slide 2/Title 1', part: { find: 'SEK million' }, text: 'in SEK million' }],
        { draft: 'new' },
      ),
      'draft',
    )
    expect(await agent.does('open', { id: deck, draft })).toMatchObject({ draft })
    expect(
      listIn(
        await agent.does('fetch', { id: deck, draft, what: 'picture', places: ['Slide 1', 'Slide 2'] }),
        'pictures',
        Source,
      ),
    ).toHaveLength(2)
    expect(
      await agent.does('merge', { id: deck, draft, baseRevision: revisionOf(await agent.does('fetch', { id: deck })) }),
    ).toMatchObject({ status: 'merged' })
    for (const id of [book, deck, memo])
      expect(
        listIn(await agent.does('fetch', { id, what: 'trace', only: 'no_source' }), 'sources', Source).map(
          (s) => s.value,
        ),
      ).toEqual([])
    const last = await agent.does('download', { id: deck, format: 'pdf' })
    expect(numberIn(last)).toBeGreaterThan(2)
    expect(agent.said).toMatchObject({ refusals: 0 })
    expect(agent.said.calls).toBeLessThan(30)
    expect(agent.said.characters).toBeLessThan(60_000)
  }, 100_000)
})
