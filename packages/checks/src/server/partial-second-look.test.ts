import type { Reply } from '@office/server'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { agentOf, good, idIn, joins, numberIn, saying, type Caller } from './test-office.ts'
import { agentsOffice, type AgentsOffice } from './working-agent.ts'

type Edit = Readonly<Record<string, unknown>>
const write = (at: string, value: number) => ({ edit: 'setCells', at, values: [[value]] })
const row = { edit: 'insertRows', before: 'Sheet1!2', values: [['Units', 7]] }
const column = { edit: 'insertColumns', before: 'Sheet1!B', count: 1 }

describe('a second look that shows only the row or only the column of a cell', () => {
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
  const plan = async (): Promise<string> => {
    const id = idIn(await ann.do('create', { type: 'spreadsheet', title: 'Plan', in: office.acme.shared }))
    const values = [
      ['Item', 2026, 2027],
      ['Revenue', 500, 560],
      ['Costs', 380, 410],
      ['EBITDA', 120, 150],
    ]
    await ann.edit(id, [{ edit: 'setCells', at: 'Sheet1!A1', values }])
    return id
  }
  const trail = (look: Reply) => ({ request: idIn(look, 'request'), seen: [idIn(look, 'seen')] })
  const again = (id: string, look: Reply, place: string) => agent.read(id, { place, ...trail(look) })
  const send = (id: string, look: Reply, edit: Edit) =>
    agent.send('edit', {
      id,
      changeId: agent.changeId(),
      ...trail(look),
      baseRevision: numberIn(look),
      edits: [edit],
    })
  const readThenMove = async (place: string, move: Edit): Promise<readonly [string, Reply]> => {
    const id = await plan(),
      look = await agent.read(id, { place })
    await mia.edit(id, [move])
    return [id, look]
  }

  it('E03 still knows which row was meant after a look at other cells of the same column [cap:ACTION-EDIT]', async () => {
    for (const place of ['Sheet1!A1:B1', 'Sheet1!B1', 'Sheet1!B2:B3']) {
      const [id, look] = await readThenMove('Sheet1!A4:B4', row)
      expect(await send(id, await again(id, look, place), write('Sheet1!B4', 130))).toMatchObject({
        refused: 'changed_since',
        message: saying('Sheet1!B4 has moved to Sheet1!B5'),
      })
    }
  })
  it('E03 still knows which column was meant after a look at the names of the rows [cap:ACTION-EDIT]', async () => {
    const [id, look] = await readThenMove('Sheet1!B1:B4', column)
    expect(await send(id, await again(id, look, 'Sheet1!A4'), write('Sheet1!B4', 130))).toMatchObject({
      refused: 'changed_since',
      message: saying('Sheet1!B4 has moved to Sheet1!C4'),
    })
  })
  it('E03 forgets the first look once two later ones showed the new row and the new column [cap:ACTION-EDIT]', async () => {
    const [id, look] = await readThenMove('Sheet1!A4:B4', row),
      headers = await again(id, look, 'Sheet1!B1')
    expect(await send(id, await again(id, headers, 'Sheet1!A4'), write('Sheet1!B4', 390))).toMatchObject({
      status: 'done',
    })
  })
  it('E03 lets the agent write the cell in its new place after the refusal [cap:ACTION-EDIT]', async () => {
    const [id, look] = await readThenMove('Sheet1!A4:B4', row),
      headers = await again(id, look, 'Sheet1!A1:B1')
    expect(await send(id, headers, write('Sheet1!B4', 130))).toMatchObject({ refused: 'changed_since' })
    const fresh = await again(id, headers, 'Sheet1!A4:B5')
    good(await send(id, fresh, write('Sheet1!B5', 130)))
    const { cells } = await ann.do('fetch', { id, what: 'content' })
    expect(JSON.stringify(cells)).toContain('130')
    expect(JSON.stringify(cells)).toContain('380')
  })
  it('E03 keeps the row in mind through an edit of its own and a third look [cap:ACTION-EDIT]', async () => {
    const [id, look] = await readThenMove('Sheet1!A4:B4', row),
      headers = await again(id, look, 'Sheet1!A1:B1'),
      saved = good(await send(id, headers, write('Sheet1!B1', 2028))),
      third = await again(id, saved, 'Sheet1!C1')
    expect(await send(id, third, write('Sheet1!B4', 130))).toMatchObject({ refused: 'changed_since' })
  })
})
