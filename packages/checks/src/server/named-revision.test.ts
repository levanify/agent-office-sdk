import type { Reply } from '@office/server'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { Schema } from 'effect'
import { agentOf, good, idIn, joins, listIn, numberIn, saying, type Caller } from './test-office.ts'
import { agentsOffice, type AgentsOffice } from './working-agent.ts'

type Edit = Readonly<Record<string, unknown>>
const front = { edit: 'addSlide', layout: 'Title Only', where: 'start', title: 'Cover' }
const rename = (place: string, text: string) => ({ edit: 'setText', at: place + '/Title 1', text })

describe('a slide number belongs to the revision that is sent with it', () => {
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
  const made = async (): Promise<string> => {
    const id = idIn(await ann.do('create', { type: 'deck', title: 'Report', in: office.acme.shared }))
    await ann.edit(
      id,
      ['Revenue', 'Costs', 'Outlook'].map((title) => ({ ...front, where: 'end', title })),
    )
    return id
  }
  const titles = async (id: string): Promise<readonly string[]> =>
    listIn(
      await ann.do('fetch', { id, what: 'outline' }),
      'outline',
      Schema.Struct({ place: Schema.String, title: Schema.String }),
    )
      .filter((e) => /^Slide \d+$/.test(e.place))
      .map((e) => e.title.split(' (')[0] ?? '')
  const send = (who: Caller, id: string, look: Reply, base: number, edits: readonly Edit[]) =>
    who.send('edit', {
      id,
      changeId: who.changeId(),
      request: idIn(look, 'request'),
      seen: [idIn(look, 'seen')],
      baseRevision: base,
      edits,
    })
  const idOf = async (id: string, title: string): Promise<string> => {
    const found = listIn(await ann.read(id), 'text', Schema.Struct({ text: Schema.String, id: Schema.String })).find(
      (t) => t.text === title,
    )
    return found?.id.split('/')[0] ?? ''
  }

  it('E03 saves an edit of a person whose browser asked for the newest outline first [cap:ACTION-EDIT]', async () => {
    const id = await made(),
      onScreen = numberIn(await ann.do('fetch', { id, what: 'outline' }))
    await mia.edit(id, [front])
    const askedBySaving = await ann.do('fetch', { id, what: 'outline', limit: 1 })
    expect(await send(ann, id, askedBySaving, onScreen, [rename('Slide 1', 'Revenue 2027')])).toMatchObject({
      status: 'done',
    })
    expect(await titles(id)).toEqual(['Cover', 'Revenue 2027', 'Costs', 'Outlook'])
  })
  it('E03 says which revision gives a number which meaning when an agent sends the older one [cap:ACTION-EDIT]', async () => {
    const id = await made(),
      first = await agent.read(id)
    await mia.edit(id, [front])
    const newest = await agent.read(id, { request: idIn(first, 'request'), seen: [idIn(first, 'seen')] })
    const no = await send(agent, id, newest, numberIn(first), [rename('Slide 2', 'Wrong')])
    expect(no).toMatchObject({
      refused: 'changed_since',
      message: saying(`Slide 2 is Costs (${await idOf(id, 'Costs')}) in revision ${numberIn(first)}, which you sent`),
    })
    expect(no).toMatchObject({
      message: saying(`Revenue (${await idOf(id, 'Revenue')}) in revision ${numberIn(newest)}`),
    })
    expect(await titles(id)).toEqual(['Cover', 'Revenue', 'Costs', 'Outlook'])
  })
  it('E03 offers the lasting ID of both slides, because the agent may mean either [cap:ACTION-EDIT]', async () => {
    const id = await made(),
      first = await agent.read(id)
    await mia.edit(id, [front])
    const noted = good(await send(agent, id, first, numberIn(first), [rename('Slide 3', 'Outlook 2027')]))
    expect(noted).toMatchObject({ notes: [saying('Slides 1–3 are now 2–4')] })
    const no = await send(agent, id, noted, numberIn(noted), [rename('Slide 3', 'Costs 2027')])
    const outlook = await idOf(id, 'Outlook 2027'),
      costs = await idOf(id, 'Costs')
    expect(no).toMatchObject({
      refused: 'changed_since',
      message: saying(`Use ${outlook}/Title 1 or ${costs}/Title 1, whichever you mean`),
    })
    expect(await send(agent, id, noted, numberIn(noted), [rename(costs, 'Costs 2027')])).toMatchObject({
      status: 'done',
    })
    expect(await titles(id)).toEqual(['Cover', 'Revenue', 'Costs 2027', 'Outlook 2027'])
  })
  it('E03 does not say that a cell has moved when an agent sends the older revision [cap:ACTION-EDIT]', async () => {
    const id = idIn(await ann.do('create', { type: 'spreadsheet', title: 'Plan', in: office.acme.shared }))
    await ann.edit(id, [{ edit: 'setCells', at: 'Sheet1!A1', values: [['Revenue'], ['Costs'], ['Outlook']] }])
    const cells = (more = {}) => agent.read(id, { place: 'Sheet1!A1:A3', ...more })
    const first = await cells()
    await mia.edit(id, [{ edit: 'insertRows', before: 'Sheet1!1', count: 1 }])
    const newest = await cells({ request: idIn(first, 'request'), seen: [idIn(first, 'seen')] })
    expect(
      await send(agent, id, newest, numberIn(first), [{ edit: 'setCells', at: 'Sheet1!A1', values: [['Wrong']] }]),
    ).toMatchObject({
      refused: 'changed_since',
      message: saying(
        `Sheet1!A1 is another cell in revision ${numberIn(first)}, which you sent, than in revision ${numberIn(newest)}, which you read`,
      ),
    })
  })
})
