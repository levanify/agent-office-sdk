import type { Reply } from '@office/server'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { agentOf, good, idIn, joins, numberIn, saying, type Caller } from './test-office.ts'
import { agentsOffice, type AgentsOffice } from './working-agent.ts'

type Edit = Readonly<Record<string, unknown>>
const slide = (where: string, title: string) => ({ edit: 'addSlide', layout: 'Title Only', where, title })
const rename = (place: string, text: string) => ({ edit: 'setText', at: place + '/Title 1', text })
const write = (at: string, value: string | number) => ({ edit: 'setCells', at, values: [[value]] })
const rowOnTop = { edit: 'insertRows', before: 'Sheet1!1', count: 1 }
const columnInFront = { edit: 'insertColumns', before: 'Sheet1!A', count: 1 }
const farAway = write('Sheet1!H30', 1)
const cells = { place: 'Sheet1!A1:B3' }

describe('which of several reads an address belongs to', () => {
  let office: AgentsOffice, ann: Caller, mia: Caller, agent: Caller
  beforeAll(async () => {
    office = await agentsOffice()
    ann = office.acme.boss
    mia = await joins(office.its.office, office.acme, 'mia', 'editor')
    agent = await agentOf(ann)
  }, 60_000)
  afterAll(async () => {
    await office.close()
  })
  const made = async (type: string, edits: readonly Edit[]): Promise<string> => {
    const id = idIn(await ann.do('create', { type, title: 'Report', in: office.acme.shared }))
    for (const one of edits) await ann.edit(id, [one])
    return id
  }
  const report = () => made('deck', [slide('end', 'Revenue'), slide('end', 'Costs'), slide('end', 'Outlook')])
  const plan = () =>
    made('spreadsheet', [
      {
        edit: 'setCells',
        at: 'Sheet1!A1',
        values: [
          ['Revenue', 52],
          ['Costs', 31],
          ['Outlook', 70],
        ],
      },
    ])
  const trail = (look: Reply) => ({ request: idIn(look, 'request'), seen: [idIn(look, 'seen')] })
  const send = (id: string, look: Reply, edit: Edit, more: Readonly<Record<string, unknown>> = {}) =>
    agent.send('edit', {
      id,
      changeId: agent.changeId(),
      ...trail(look),
      baseRevision: numberIn(look),
      edits: [edit],
      ...more,
    })
  const afterMove = async (id: string, move: Edit): Promise<Reply> => {
    const look = await agent.read(id, cells)
    await mia.edit(id, [move])
    return good(await send(id, look, farAway))
  }

  it('E03 saves what a person typed in the panel of a chat before the panel looked again [cap:ACTION-EDIT]', async () => {
    const id = await plan(),
      whileTyping = await agent.read(id, cells)
    await mia.edit(id, [rowOnTop])
    const lookedAgain = await agent.read(id, { place: 'Sheet1!A1:B4', ...trail(whileTyping) })
    const saved = await send(id, lookedAgain, write('Sheet1!B2', 39), {
      baseRevision: numberIn(whileTyping),
      reliedOn: [idIn(whileTyping, 'seen')],
    })
    expect(saved).toMatchObject({ status: 'done', changes: [{ place: 'Sheet1!B3' }] })
  })
  it('E03 also checks an edit that opens a new draft [cap:ACTION-EDIT]', async () => {
    const id = await report(),
      look = await agent.read(id)
    await mia.edit(id, [slide('start', 'Cover')])
    const next = good(await send(id, look, rename('Slide 3', 'Outlook 2027')))
    expect(await send(id, next, rename('Slide 2', 'Costs 2027'), { draft: 'new' })).toMatchObject({
      refused: 'changed_since',
      message: saying('Slide 2 was Costs'),
    })
  })
  it('E03 checks whole columns and rows inside a formula [cap:ACTION-EDIT]', async () => {
    const columns = await plan()
    expect(
      await send(columns, await afterMove(columns, columnInFront), write('Sheet1!K40', '=SUM(B:B)')),
    ).toMatchObject({
      refused: 'changed_since',
      message: saying('Sheet1!B:B has moved to Sheet1!C:C'),
    })
    const rows = await plan()
    expect(await send(rows, await afterMove(rows, rowOnTop), write('Sheet1!K40', '=SUM(Sheet1!2:2)'))).toMatchObject({
      refused: 'changed_since',
      message: saying('Sheet1!2:2 has moved to Sheet1!3:3'),
    })
  })
  it('E03 takes the sheet of a bare cell in a formula from the cell that gets the formula [cap:ACTION-EDIT]', async () => {
    const id = await plan()
    await ann.edit(id, [{ edit: 'addSheet', name: 'Inputs' }])
    const next = await afterMove(id, rowOnTop)
    const edit = { edit: 'setCells', values: [['=Inputs!A1+B2']], at: 'Sheet1!K40' }
    expect(await send(id, next, edit)).toMatchObject({
      refused: 'changed_since',
      message: saying('Sheet1!B2 has moved to Sheet1!B3'),
    })
  })
  it('E03 follows a row that the agent moved first and somebody else moved again [cap:ACTION-EDIT]', async () => {
    const id = await plan(),
      look = await agent.read(id, cells),
      own = good(await send(id, look, rowOnTop))
    await mia.edit(id, [rowOnTop])
    const next = good(await send(id, own, farAway))
    expect(await send(id, next, write('Sheet1!C3', 'Costs are audited'))).toMatchObject({
      refused: 'changed_since',
      message: saying('Sheet1!C3 has moved to Sheet1!C4'),
    })
  })
  it('E03 names both slides also when the newest read is not the newest change [cap:ACTION-EDIT]', async () => {
    const id = await report(),
      first = await agent.read(id)
    await mia.edit(id, [slide('start', 'Cover')])
    const second = await agent.read(id, { place: 'Slide 1', ...trail(first) })
    await mia.edit(id, [slide('end', 'Appendix')])
    expect(await send(id, second, rename('Slide 1', 'Revenue 2027'), { baseRevision: numberIn(first) })).toMatchObject({
      refused: 'changed_since',
      message: saying('Slide 1 is Revenue'),
    })
    expect(await send(id, second, rename('Slide 1', 'Revenue 2027'), { baseRevision: numberIn(first) })).toMatchObject({
      message: saying('and Cover ('),
    })
  })
  it('E03 leaves the choices of an input rule alone [cap:ACTION-EDIT]', async () => {
    const id = await plan(),
      look = await agent.read(id, { place: 'Sheet1!A1:Q3' })
    await mia.edit(id, [{ edit: 'insertRows', before: 'Sheet1!1', count: 1 }])
    const next = good(await send(id, look, farAway))
    const rule = { edit: 'setInputRule', range: 'Sheet1!K40', rule: { allow: 'list', from: ['Q1', 'Q2'] } }
    expect(await send(id, next, rule)).toMatchObject({ status: 'done' })
  })
})
