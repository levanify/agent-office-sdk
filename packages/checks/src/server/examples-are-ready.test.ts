import { isRefusal, type RawEdit } from '@office/core'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { z } from 'zod'
import { trackedDocument } from '../documents/tracked-document.ts'
import { sent } from './changed-in-office.ts'
import { filesForExamples, type Prepared } from './examples.data.ts'
import { good, idIn, listIn } from './test-office.ts'
import { agentsOffice, type AgentsOffice, type WorkingAgent } from './working-agent.ts'

const Listed = z.looseObject({ name: z.string(), example: z.looseObject({ edit: z.string() }) }), Remark = z.looseObject({ id: z.string() }), Edits = z.array(z.looseObject({ edit: z.string() }))
const png = Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAgAAAAECAIAAAA8r+mnAAAAFUlEQVR4nGNQ8I/HihgGu4RC/H9sCAD6W0HxCqz0nwAAAABJRU5ErkJggg=='), (c) => c.charCodeAt(0))
describe('the example that an agent is given for each edit', () => {
  let office: AgentsOffice, agent: WorkingAgent, source: string, logo: string
  beforeAll(async () => {
    office = await agentsOffice()
    agent = await office.agentFor(office.acme.boss)
    source = await agent.makes('spreadsheet', 'Model', [{ edit: 'renameSheet', sheet: 'Sheet1', name: 'Model' }, { edit: 'setCells', at: 'Model!C12', values: [[48.2]] }])
    logo = await sent(office.acme.boss, 'logo.png', png)
  }, 100_000)
  afterAll(async () => { await office.close() })
  const withIds = (edits: readonly RawEdit[], ids: Readonly<Record<string, string>>): readonly RawEdit[] => Edits.parse(JSON.parse(Object.entries(ids).reduce((text, [from, to]) => text.replaceAll(`"${from}"`, JSON.stringify(to)), JSON.stringify(edits))))
  async function refusedIn({ type, edits, before, remark }: Prepared): Promise<readonly string[]> {
    const ids = { a_1: source, u_logo: logo }, id = await agent.makes(type, type, withIds(edits, ids)), noted = listIn(await agent.edits(id, [remark]), 'made', Remark).at(-1), all = { ...ids, m_1: noted?.id ?? '' }, refused: string[] = []
    const changed = type === 'document' ? idIn(await agent.does('create', { type, title: 'Changed', from: await sent(office.acme.boss, 'Changed.docx', trackedDocument()) })) : id
    const names = listIn(await agent.does('fetch', { id, what: 'edits' }), 'edits', z.looseObject({ name: z.string() })).map((e) => e.name)
    for (const { name, example } of listIn(await agent.does('fetch', { id, what: 'edits', place: names.join(' ') }), 'edits', Listed)) {
      const file = name === 'reviewChanges' ? changed : id, reply = await agent.triesEdits(file, withIds([...before[name] ?? [], example], all), name === 'rename' ? {} : { draft: 'new' })
      if (isRefusal(reply)) refused.push(`${name}: ${reply.message}`)
    }
    return refused
  }
  it.each(filesForExamples)('T20 can be sent as it is to a real $type that has what it names', async (file) => { expect(await refusedIn(file)).toEqual([]) }, 400_000)
  it('T20 can be sent as it is to a workspace', async () => {
    const boss = office.acme.boss, workspace = office.acme.shared, refused: string[] = [], folder = async (name: string): Promise<string> => listIn(await boss.edit(workspace, [{ edit: 'addFolder', name }]), 'made', Remark)[0]?.id ?? ''
    const ids = { f_1: await folder('One'), f_2: await folder('Two'), f_3: await folder('Three'), a_1: idIn(await boss.do('create', { type: 'document', title: 'Note', in: workspace })) }, names = listIn(await boss.do('fetch', { id: workspace, what: 'edits' }), 'edits', z.looseObject({ name: z.string() })).map((e) => e.name)
    for (const { name, example } of listIn(await boss.do('fetch', { id: workspace, what: 'edits', place: names.join(' ') }), 'edits', Listed)) {
      const reply = await boss.tryEdit(workspace, withIds([example], ids))
      if (isRefusal(reply)) refused.push(`${name}: ${reply.message}`)
    }
    expect(refused).toEqual([])
  }, 100_000)
})
