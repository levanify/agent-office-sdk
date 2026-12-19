import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { good, saying } from './test-office.ts'
import { agentsOffice, type AgentsOffice, type WorkingAgent } from './working-agent.ts'

const refusedLink = { refused: 'linked', message: saying('in the same call') }
const cells = [{ edit: 'setCells', at: 'Sheet1!A1', values: [[10, 20, 30], [40, 50, 60], ['Alpha', 'Beta', 'Gamma'], ['=A1*2', null, null]] }]
const cite = (at: string, web = 'https://example.com/new') => ({ edit: 'citeSource', at, web })
const writing = [
  { edit: 'setCells', at: 'Sheet1!B1', values: [[21]] },
  { edit: 'fillCells', range: 'Sheet1!A1:B1', direction: 'right' },
  { edit: 'copyCells', from: 'Sheet1!C2', to: 'Sheet1!B1' },
  { edit: 'moveCells', from: 'Sheet1!C2', to: 'Sheet1!B1' },
  { edit: 'clearCells', range: 'Sheet1!B1' },
  { edit: 'mergeCells', range: 'Sheet1!A1:B1', how: 'merge', contentMayGo: true },
] as const
describe('writing over a number that is cited or linked, and citing the new one in the same call', () => {
  let office: AgentsOffice, agent: WorkingAgent, source: string
  beforeAll(async () => {
    office = await agentsOffice()
    agent = await office.agentFor(office.acme.boss)
    source = await agent.makes('spreadsheet', 'Source', cells)
  }, 170_000)
  afterAll(async () => { await office.close() })
  const cited = async (at: string): Promise<string> => { const id = await agent.makes('spreadsheet', 'Model', cells); await agent.edits(id, [cite(at, 'https://example.com/old')]); return id }
  const sourcesAt = async (id: string, place: string): Promise<string> => JSON.stringify((await agent.does('fetch', { id, what: 'trace', place })).sources)

  it('L05 T20 lets every edit that writes cells do it, and still refuses each without the new source', async () => {
    for (const edit of writing) {
      const id = await cited('Sheet1!B1')
      expect(await agent.triesEdits(id, [edit]), edit.edit).toMatchObject(refusedLink)
      expect(await agent.triesEdits(id, [edit, cite('Sheet1!C1')]), edit.edit).toMatchObject(refusedLink)
      good(await agent.triesEdits(id, [edit, cite('Sheet1!B1')]))
      const now = await sourcesAt(id, 'Sheet1!B1')
      expect(now, edit.edit).toContain('/new')
      expect(now, edit.edit).not.toContain('/old')
    }
  }, 170_000)
  it('L05 T20 does the same for words that are replaced, a number that is sought, and a number that is linked', async () => {
    const other = { edit: 'linkTo', at: 'Sheet1!B1', artifact: source, address: 'Sheet1!A1' }
    const words = { edit: 'replaceText', find: 'Beta', replacement: 'Delta' }, sought = { edit: 'goalSeek', result: 'Sheet1!A4', wanted: 100, input: 'Sheet1!A1' }
    for (const [at, edit] of [['Sheet1!B3', words], ['Sheet1!A1', sought], ['Sheet1!B1', other]] as const) {
      const id = await cited(at)
      expect(await agent.triesEdits(id, [edit]), edit.edit).toMatchObject(refusedLink)
      good(await agent.triesEdits(id, [edit, cite(at)]))
      expect(await sourcesAt(id, at), edit.edit).not.toContain('/old')
    }
    const linked = await agent.makes('spreadsheet', 'Linked', [...cells, other])
    good(await agent.triesEdits(linked, [{ edit: 'setCells', at: 'Sheet1!B1', values: [[7]] }, { ...other, address: 'Sheet1!C1' }]))
  }, 170_000)
  it('L05 T20 asks again when one of several cells is not cited, or when rows move before the source is named', async () => {
    const id = await cited('Sheet1!B1'), over = { edit: 'setCells', at: 'Sheet1!B1', values: [[1, 2]] }
    await agent.edits(id, [cite('Sheet1!C1', 'https://example.com/old')])
    expect(await agent.triesEdits(id, [over, cite('Sheet1!B1')])).toMatchObject(refusedLink)
    expect(await agent.triesEdits(id, [over, { edit: 'insertRows', at: 'Sheet1!1:1' }, cite('Sheet1!B1:C1')])).toMatchObject(refusedLink)
    good(await agent.triesEdits(id, [over, cite('Sheet1!B1'), cite('Sheet1!C1')]))
  }, 170_000)

  it('L05 T20 replaces a linked number in a deck when the same call links or cites the new one, one for one', async () => {
    const linked = (address: string) => ({ linked: { artifact: source, address } }), at = 'Slide 1/Title 1'
    const deck = async () => await agent.makes('deck', 'Deck', [{ edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'Sales' }, { edit: 'setText', at, text: [{ text: 'Sales ' }, linked('Sheet1!A1'), { text: ' and ' }, linked('Sheet1!B1')] }])
    const typed = { edit: 'setText', at, text: 'Sales 10 and 25' }, link = (find: string, address: string) => ({ edit: 'linkTo', at, part: { find }, artifact: source, address })
    const first = await deck()
    for (const edits of [[typed], [typed, link('10', 'Sheet1!A1')], [typed, cite('Slide 1')]]) expect(await agent.triesEdits(first, edits), JSON.stringify(edits)).toMatchObject({ refused: 'invalid', message: saying('in the same call') })
    good(await agent.triesEdits(first, [typed, link('10', 'Sheet1!A1'), link('25', 'Sheet1!B1')]))
    good(await agent.triesEdits(first, [{ edit: 'setText', at, text: [linked('Sheet1!C1'), { text: ' and ' }, linked('Sheet1!A1')] }]))
    good(await agent.triesEdits(first, [{ edit: 'replaceText', find: ' and ', replacement: ' or ' }]))
    good(await agent.triesEdits(first, [{ edit: 'setText', at, text: 'Sales 31' }, cite(at), cite(at, 'https://example.com/other')]))
  }, 170_000)
  it('L05 T20 replaces a linked number in a document the same way, in a paragraph and in a cell', async () => {
    const run = (address: string) => ({ linked: { artifact: source, address } })
    const memo = async () => await agent.makes('document', 'Memo', [{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: [{ text: 'Sales ' }, run('Sheet1!A1')] }, { paragraph: 'Costs' }, { table: { content: [['Item', 'Value'], ['Sales', { linked: { artifact: source, address: 'Sheet1!B1' } }]] } }] }])
    const id = await memo(), typed = { edit: 'setText', at: 'paragraph 1', text: 'Sales 12' }, cell = { edit: 'setTableCells', table: 'table 1', cells: 'B2', content: [['25']] }
    const link = (at: string, find: string) => ({ edit: 'linkTo', at, part: { find }, artifact: source, address: 'Sheet1!C1' })
    for (const edits of [[typed], [typed, cite('paragraph 2')], [typed, { edit: 'deleteBlocks', blocks: ['paragraph 2'] }, cite('paragraph 1')], [cell, cite('table 1 A1')]]) expect(await agent.triesEdits(id, edits)).toMatchObject({ refused: 'invalid', message: saying('in the same call') })
    good(await agent.triesEdits(id, [typed, { ...cite('paragraph 1 "12"') }]))
    good(await agent.triesEdits(id, [cell, link('table 1 B2', '25')]))
    good(await agent.triesEdits(id, [{ ...cell, content: [[{ linked: { artifact: source, address: 'Sheet1!A1' } }]] }]))
    expect(await agent.triesEdits(id, [{ edit: 'deleteBlocks', blocks: ['table 1'] }, cite('paragraph 1')])).toMatchObject({ refused: 'invalid', message: saying('would remove a linked number') })
  }, 170_000)
})
