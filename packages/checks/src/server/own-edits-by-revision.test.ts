import type { Reply } from '@office/server'
import { afterAll, beforeAll, expect, it } from 'vitest'
import { agentOf, good, idIn, numberIn, saying, type Caller } from './test-office.ts'
import { agentsOffice, type AgentsOffice } from './working-agent.ts'

type Edit = Readonly<Record<string, unknown>>
let office: AgentsOffice, agent: Caller, owner: Caller
beforeAll(async () => {
  office = await agentsOffice()
  owner = office.acme.boss
  agent = await agentOf(owner)
}, 60_000)
afterAll(async () => {
  await office.close()
})
const create = async (type: string, edits: readonly Edit[]) => {
  const id = idIn(await owner.do('create', { type, title: 'Quarter', in: office.acme.shared }))
  await owner.edit(id, edits)
  return id
}
const send = (id: string, seen: Reply, revision: number, edit: Edit) =>
  agent.send('edit', {
    id,
    changeId: agent.changeId(),
    request: idIn(seen, 'request'),
    seen: [idIn(seen, 'seen')],
    baseRevision: revision,
    edits: [edit],
  })
const saved = async (id: string) => (await owner.lines(id)).join('\n')
const paragraph = (text: string, where: unknown = 'end') => ({
  edit: 'insertBlocks',
  where,
  blocks: [{ paragraph: text }],
})

it('T03 refuses the newest seen with an old revision when it would undo an own edit [cap:ACTION-EDIT]', async () => {
  const table = 'Slide 1/Sales',
    content = [
      ['Desk', 'Value'],
      ['East', '100'],
      ['West', '200'],
    ]
  const id = await create('deck', [
    { edit: 'addSlide', where: 'end', layout: 'Title Only', title: 'East and West' },
    { edit: 'addTable', slide: 'Slide 1', name: 'Sales', position: { x: 60, y: 140, width: 400 }, content },
  ])
  const write = (cells: string, value: string) => ({ edit: 'setTableCells', table, cells, content: [[value]] })
  const read = await agent.read(id),
    first = good(await send(id, read, numberIn(read), write('B3', '270')))
  const second = await send(id, first, numberIn(read), write('B2', '125'))
  expect(second).toMatchObject({ refused: 'changed_since', message: saying('revision') })
  expect(await saved(id)).toContain('West | 270')
  good(await send(id, first, numberIn(first), write('B2', '125')))
  expect(await saved(id)).toContain('East | 125\nWest | 270')
})
it('T03 keeps two insertions at one place from the same reading [cap:ACTION-EDIT]', async () => {
  const id = await create('document', [paragraph('Sales rose.'), paragraph('Outlook.')])
  const read = await agent.read(id)
  for (const where of ['end', { after: 'paragraph 1' }])
    for (const text of ['One', 'Two']) good(await send(id, read, numberIn(read), paragraph(`${text} more.`, where)))
  expect((await saved(id)).match(/(?:One|Two) more\./g)).toHaveLength(4)
})
