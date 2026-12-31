import { giving, isRefusal, type RawEdit } from '@office/core'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { Schema } from 'effect'
import { fileToEmbed } from '../decks/files-to-embed.ts'
import { syntheticWave } from '../decks/try-deck.ts'
import { sent } from './changed-in-office.ts'
import { filesForExamples, type Prepared } from './files-for-examples.ts'
import { agentOf, idIn, listIn, type Caller } from './test-office.ts'
import { withTrackedChanges, withWhatOnlyExcelKnows } from './uploaded-for-examples.ts'
import { agentsOffice, WorkingAgent, type AgentsOffice } from './working-agent.ts'

const Listed = giving({ name: Schema.String, example: giving({ edit: Schema.String }) }),
  Remark = giving({ id: Schema.String }),
  Edits = Schema.Array(giving({ edit: Schema.String }))
const atOnce = 8,
  png = Uint8Array.from(
    atob(
      'iVBORw0KGgoAAAANSUhEUgAAAAgAAAAECAIAAAA8r+mnAAAAFUlEQVR4nGNQ8I/HihgGu4RC/H9sCAD6W0HxCqz0nwAAAABJRU5ErkJggg==',
    ),
    (c) => c.charCodeAt(0),
  )
describe('the example that an agent is given for each edit', () => {
  let office: AgentsOffice,
    key: Caller,
    agent: WorkingAgent,
    source: string,
    logo: string,
    voice: string,
    workbook: string
  beforeAll(async () => {
    office = await agentsOffice()
    key = await agentOf(office.acme.boss)
    agent = new WorkingAgent(key)
    source = await agent.makes('spreadsheet', 'Model', [
      { edit: 'renameSheet', sheet: 'Sheet1', name: 'Model' },
      { edit: 'setCells', at: 'Model!C12', values: [[48.2]] },
    ])
    logo = await sent(office.acme.boss, 'logo.png', png)
    voice = await sent(office.acme.boss, 'voice.wav', syntheticWave())
    workbook = await sent(office.acme.boss, 'budget.xlsx', fileToEmbed('xlsx', 'Budget'))
  }, 100_000)
  afterAll(async () => {
    await office.close()
  })
  const withIds = (edits: readonly RawEdit[], ids: Readonly<Record<string, string>>): readonly RawEdit[] =>
    Schema.decodeUnknownSync(Edits)(
      JSON.parse(
        Object.entries(ids).reduce(
          (text, [from, to]) => text.replaceAll(`"${from}"`, JSON.stringify(to)),
          JSON.stringify(edits),
        ),
      ),
    )
  async function refusedIn({ type, edits, before, remark }: Prepared): Promise<readonly string[]> {
    const ids = { a_1: source, u_logo: logo, u_audio: voice, u_workbook: workbook },
      id = await agent.makes(type, type, withIds(edits, ids)),
      refused: string[] = []
    const uploaded = async (
      names: readonly string[],
      ending: string,
      bytes: Uint8Array,
    ): Promise<readonly (readonly [string, string])[]> => {
      const its = idIn(
        await agent.does('create', {
          type,
          title: 'Uploaded',
          asNew: true,
          from: await sent(office.acme.boss, `Uploaded.${ending}`, bytes),
        }),
      )
      return names.map((name) => [name, its])
    }
    const elsewhere = new Map(
      type === 'deck'
        ? []
        : await (type === 'document'
            ? uploaded(['reviewChanges'], 'docx', withTrackedChanges())
            : uploaded(
                ['setOutsideLinks', 'confirmResults'],
                'xlsx',
                withWhatOnlyExcelKnows(await agent.bytesOf(await agent.does('download', { id, format: 'office' }))),
              )),
    )
    await agent.edits(id, [remark])
    const all = {
      ...ids,
      m_1: listIn(await agent.does('fetch', { id, what: 'comments' }), 'comments', Remark)[0]?.id ?? '',
    }
    const names = listIn(
      await agent.does('fetch', { id, what: 'edits' }),
      'edits',
      giving({ name: Schema.String }),
    ).map((e) => e.name)
    const listed = listIn(await agent.does('fetch', { id, what: 'edits', place: names.join(' ') }), 'edits', Listed)
    const refusal = async ({ name, example }: typeof Listed.Type): Promise<readonly string[]> => {
      const file = elsewhere.get(name) ?? id,
        task = new WorkingAgent(key)
      await task.does('fetch', { id: file, what: 'outline' })
      const reply = await task.triesEdits(
        file,
        withIds([...(before[name] ?? []), example], all),
        name === 'rename' ? {} : { draft: 'new' },
      )
      return isRefusal(reply) ? [`${name}: ${reply.message}`] : []
    }
    for (let i = 0; i < listed.length; i += atOnce)
      refused.push(...(await Promise.all(listed.slice(i, i + atOnce).map(refusal))).flat())
    expect(listed.length).toBe(names.length)
    return refused
  }
  it.each(filesForExamples)(
    'T20 can be sent as it is to a real $type that has what it names',
    async (file) => {
      expect(await refusedIn(file)).toEqual([])
    },
    1_200_000,
  )
  it('T20 shows an agent an example for each newer deck edit and nothing for a name that does not exist [cap:ACTION-EDIT]', async () => {
    const id = await agent.makes('deck', 'Newer edits', []),
      wanted = ['addInk', 'setMedia', 'setDiagram', 'setSection', 'setObject'],
      told = await agent.does('fetch', { id, what: 'edits', place: wanted.join(' ') })
    const examples = listIn(told, 'edits', Listed).map(({ name, example }) => [name, example.edit])
    expect(examples).toHaveLength(wanted.length)
    expect(Object.fromEntries(examples)).toEqual(Object.fromEntries(wanted.map((name) => [name, name])))
    expect(await agent.tries('fetch', { id, what: 'edits', place: 'setNothing' })).toHaveProperty('refused')
  })
  it('T20 can be sent as it is to a workspace', async () => {
    const boss = office.acme.boss,
      workspace = office.acme.shared,
      refused: string[] = [],
      folder = async (name: string): Promise<string> =>
        listIn(await boss.edit(workspace, [{ edit: 'addFolder', name }]), 'made', Remark)[0]?.id ?? ''
    const ids = {
        f_1: await folder('One'),
        f_2: await folder('Two'),
        f_3: await folder('Three'),
        a_1: idIn(await boss.do('create', { type: 'document', title: 'Note', in: workspace })),
      },
      names = listIn(
        await boss.do('fetch', { id: workspace, what: 'edits' }),
        'edits',
        giving({ name: Schema.String }),
      ).map((e) => e.name)
    for (const { name, example } of listIn(
      await boss.do('fetch', { id: workspace, what: 'edits', place: names.join(' ') }),
      'edits',
      Listed,
    )) {
      const reply = await boss.tryEdit(workspace, withIds([example], ids))
      if (isRefusal(reply)) refused.push(`${name}: ${reply.message}`)
    }
    expect(refused).toEqual([])
  }, 100_000)
})
