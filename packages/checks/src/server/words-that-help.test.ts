import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { good, matching, saying } from './test-office.ts'
import { agentsOffice, model, type AgentsOffice, type WorkingAgent } from './working-agent.ts'

const where = { addFootnote: { at: 'paragraph 1', text: 'Unaudited' }, addReference: { at: 'paragraph 1', to: 'Results', show: 'text' } }
describe('refusals that say what to do, with words that mean the same in every type', () => {
  let office: AgentsOffice, agent: WorkingAgent, memo: string, deck: string, sheet: string
  beforeAll(async () => {
    office = await agentsOffice()
    agent = await office.agentFor(office.acme.boss)
    memo = await agent.makes('document', 'Memo', [{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Sales grew in 2026 and costs fell in 2026' }, { paragraph: 'Results', named: 'Heading 1' }, { table: { content: [['Item', 'Value'], ['Sales', '300']] } }] }])
    deck = await agent.makes('deck', 'Deck', [{ edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'Sales in 2026, costs in 2026' }])
    sheet = await agent.makes('spreadsheet', 'Model', model)
  }, 100_000)
  afterAll(async () => { await office.close() })

  it('W09 T20 takes the second of two equal words for a note and a reference, in the form that the refusal shows', async () => {
    for (const [edit, rest] of Object.entries(where)) {
      const refused = await agent.triesEdits(memo, [{ edit, ...rest, behind: '2026' }])
      expect(refused).toMatchObject({ refused: 'invalid', message: saying('appears 2 times there. Say which one, such as { "find": "2026", "which": 1 }') })
      good(await agent.triesEdits(memo, [{ edit, ...rest, behind: { find: '2026', which: 2 } }]))
    }
    expect(await agent.triesEdits(memo, [{ edit: 'splitParagraph', at: 'paragraph 1', before: 'in 2026' }])).toMatchObject({ refused: 'invalid', message: saying('"which": 1') })
    expect(JSON.stringify(await agent.reads(memo, 'paragraph 1'))).toMatch(/fell in 2026.*Results/)
  }, 60_000)
  it('W09 T20 takes it for a picture between words too', async () => {
    const picture = (behind: unknown) => [{ edit: 'addPicture', where: { in: 'paragraph 1', behind }, upload: 'up_none', description: 'Logo' }]
    expect(await agent.triesEdits(memo, picture('in 20'))).toMatchObject({ message: saying('"which": 1') })
    expect(await agent.triesEdits(memo, picture({ find: 'in 20', which: 2 }))).toMatchObject({ message: saying('There is no upload') })
  }, 60_000)
  it('T20 shows how a colour is written in every type that does not take the form of an agent', async () => {
    const fill = { fixed: '#FFF2CC' }, wrong = [
      await agent.triesEdits(memo, [{ edit: 'setTableCells', table: 'table 1', cells: 'A1:B1', style: { fill } }]), await agent.triesEdits(sheet, [{ edit: 'setStyle', range: 'Sheet1!A1', fill }]),
      await agent.triesEdits(deck, [{ edit: 'setTextStyle', at: 'Slide 1/Title 1', style: { colour: fill } }]),
    ]
    for (const refused of wrong) expect(refused).toMatchObject({ refused: 'invalid', message: matching(/Here "[a-z.]+" takes string .*such as #1F/) })
  }, 60_000)
  it('L05 T20 changes a cited input in the same call that cites the new number, and keeps the old rule for a call that does not', async () => {
    const cite = (web: string) => ({ edit: 'citeSource', at: 'Sheet1!B5', web }), write = (value: number) => ({ edit: 'setCells', at: 'Sheet1!B5', values: [[value]] })
    await agent.edits(sheet, [cite('https://example.com/q3')])
    expect(await agent.triesEdits(sheet, [write(150)])).toMatchObject({ refused: 'linked', message: saying('cites the new number with citeSource') })
    await agent.edits(sheet, [write(150), cite('https://example.com/q4')])
    const { sources } = await agent.does('fetch', { id: sheet, what: 'trace', place: 'Sheet1!B5' })
    expect(JSON.stringify(sources)).toContain('q4')
    expect(JSON.stringify(sources)).not.toContain('q3')
  }, 60_000)
})
