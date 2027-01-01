import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { joinedTypes, type Office, type Reply } from '@office/server'
import { Schema } from 'effect'
import { fontFolder } from '../access/office-with-real-files.ts'
import { pausedAfter, waitsOrEnds } from './pausing.ts'
import {
  agentOf,
  company,
  good,
  idIn,
  joins,
  listIn,
  makePlace,
  numberIn,
  openOffice,
  saying,
  type Caller,
  type Company,
  type Place,
} from './test-office.ts'

const Entry = Schema.Struct({ text: Schema.String })
const slide = (title: string, where = 'end') => ({ edit: 'addSlide', layout: 'Title Only', where, title })
describe('an agent and a colleague who save in the same moment, on two servers', () => {
  let place: Place, one: Office, two: Office, acme: Company, mia: Caller, agent: Caller, other: Caller
  beforeAll(async () => {
    place = await makePlace()
    const types = await joinedTypes(fontFolder)
    one = openOffice(place, { server: 'one', types })
    two = openOffice(place, { server: 'two', types })
    acme = await company(one, 'acme')
    mia = (await joins(one, acme, 'mia', 'editor')).on(two)
    agent = await agentOf(acme.boss)
    other = (await agentOf(acme.boss, false, 'Second')).on(two)
  }, 120_000)
  afterAll(async () => {
    await two.close()
    await one.close()
    await place.drop()
  }, 60_000)
  const made = async () => {
    const id = idIn(await acme.boss.do('create', { type: 'deck', title: 'Example', in: acme.shared }))
    await acme.boss.edit(
      id,
      ['Revenue', 'Costs', 'Outlook'].map((title) => slide(title)),
    )
    return id
  }
  const titles = async (id: string) =>
    listIn(await acme.boss.read(id), 'text', Entry).flatMap(({ text }) => (text === '' ? [] : [text]))
  const sends = (who: Caller, id: string, look: Reply, edits: readonly object[]) =>
    who.send('edit', {
      id,
      changeId: who.changeId(),
      request: idIn(look, 'request'),
      seen: [idIn(look, 'seen')],
      baseRevision: numberIn(look),
      edits,
    })
  const costs = (n: number) => [{ edit: 'setText', at: `Slide ${n}/Title 1`, text: 'Costs 2027' }]

  it('E03 lets nobody move a slide between the check of an edit and its save [cap:ACTION-EDIT]', async () => {
    const id = await made(),
      look = await agent.read(id),
      hers = await mia.do('fetch', { id, what: 'outline' }),
      paused = await pausedAfter(place, 'insert', 'change', `new.artifact_id = '${id}'`),
      its = sends(agent, id, look, costs(2))
    await paused.reached()
    const cover = sends(mia, id, hers, [slide('Cover', 'start')])
    await waitsOrEnds(place, cover)
    await paused.goOn()
    good(await its)
    expect(await cover).toMatchObject({ refused: 'changed_since' })
    await paused.drop()
    await mia.edit(id, [slide('Cover', 'start')])
    expect(await titles(id)).toEqual(['Cover', 'Revenue', 'Costs 2027', 'Outlook'])
  }, 60_000)
  it('E03 checks an edit against a cover that was being saved when the edit arrived [cap:ACTION-EDIT]', async () => {
    const id = await made(),
      read = await agent.read(id)
    await mia.edit(id, [slide('Cover', 'start')])
    const known = good(await sends(agent, id, read, [{ ...costs(3)[0], text: 'Outlook 2027' }])),
      paused = await pausedAfter(place, 'insert', 'change', `new.artifact_id = '${id}'`),
      second = sends(mia, id, await mia.do('fetch', { id, what: 'outline' }), [slide('Agenda', 'start')])
    await paused.reached()
    const its = sends(agent, id, known, costs(2))
    await waitsOrEnds(place, its)
    await paused.goOn()
    await second
    await paused.drop()
    expect(await its).toMatchObject({ refused: 'changed_since', message: saying('Costs') })
    expect(await titles(id)).toEqual(['Agenda', 'Cover', 'Revenue', 'Costs', 'Outlook 2027'])
  }, 60_000)
  it('E03 protects the slide of one agent from an insertion by another agent of the same person [cap:ACTION-EDIT]', async () => {
    const id = await made(),
      read = await agent.read(id)
    good(await sends(other, id, await other.do('fetch', { id, what: 'outline' }), [slide('Cover', 'start')]))
    const known = good(await sends(agent, id, read, [{ ...costs(3)[0], text: 'Outlook 2027' }]))
    expect(await sends(agent, id, known, costs(2))).toMatchObject({
      refused: 'changed_since',
      message: saying('Costs'),
    })
    expect(await titles(id)).toEqual(['Cover', 'Revenue', 'Costs', 'Outlook 2027'])
  }, 60_000)
})
