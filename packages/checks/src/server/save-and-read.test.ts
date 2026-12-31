import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import {
  agentOf,
  company,
  idIn,
  joins,
  listIn,
  makePlace,
  numberIn,
  openOffice,
  type Company,
  type Place,
} from './test-office.ts'
import { Schema } from 'effect'
import type { Office } from '@office/server'

describe('saving and reading', () => {
  let place: Place, office: Office, acme: Company
  beforeAll(async () => {
    place = await makePlace()
    office = openOffice(place)
    acme = await company(office, 'acme')
  }, 60_000)
  afterAll(async () => {
    await office.close()
    await place.drop()
  })

  it('E01 makes a file, edits it and reads back exactly what was written', async () => {
    const id = await acme.boss.note('Budget', ['Rent', 100, 250], acme.shared)
    expect(await acme.boss.lines(id)).toEqual(['Rent', '100', '250'])
    const total = await acme.boss.read(id, { place: 'total' })
    expect(total['cells']).toEqual([[{ state: 'calculated', value: 350 }]])
    expect(numberIn(total)).toBe(1)
  })
  it('T06 gives the same reply for the same changeId, and refuses other content under it', async () => {
    const id = await acme.boss.note('Once', [1], acme.shared),
      look = await acme.boss.read(id),
      changeId = acme.boss.changeId()
    const input = {
      id,
      changeId,
      request: idIn(look, 'request'),
      seen: [idIn(look, 'seen')],
      baseRevision: 1,
      edits: [{ edit: 'insertLine', after: 'L1', line: { number: 2 } }],
    }
    const first = await acme.boss.send('edit', input),
      second = await acme.boss.send('edit', input)
    expect(first).toMatchObject({ status: 'done', revision: 2 })
    expect(second).toMatchObject({
      status: 'done',
      revision: 2,
      change: listIn(
        await acme.boss.do('fetch', { id, what: 'history', limit: 1 }),
        'changes',
        Schema.Struct({ id: Schema.String }),
      )[0]?.id,
    })
    expect(await acme.boss.lines(id)).toEqual(['1', '2'])
    expect(await acme.boss.send('edit', { ...input, edits: [{ edit: 'deleteLine', at: 'L1' }] })).toMatchObject({
      refused: 'invalid',
    })
  })
  it('E07 saves changes to different lines from one base, and refuses two to the same line', async () => {
    const ben = await joins(office, acme, 'ben', 'editor'),
      id = await acme.boss.note('Both', ['a', 'b', 'c'], acme.shared),
      mine = await acme.boss.read(id),
      his = await ben.read(id)
    const send = (who: typeof ben, look: typeof mine, at: string, text: string) =>
      who.send('edit', {
        id,
        changeId: who.changeId(),
        request: idIn(look, 'request'),
        seen: [idIn(look, 'seen')],
        reliedOn: [idIn(look, 'seen')],
        baseRevision: 1,
        edits: [{ edit: 'setLine', at, to: { text } }],
      })
    expect(await send(acme.boss, mine, 'L1', 'A')).toMatchObject({ status: 'done' })
    expect(await send(ben, his, 'L1', 'other')).toMatchObject({ refused: 'changed_since' })
    const agent = await agentOf(ben)
    const only = await agent.read(id, { place: 'L3' })
    expect(
      await agent.send('edit', {
        id,
        changeId: agent.changeId(),
        request: idIn(only, 'request'),
        seen: [idIn(only, 'seen')],
        baseRevision: 1,
        edits: [{ edit: 'setLine', at: 'L3', to: { text: 'C' } }],
      }),
    ).toMatchObject({ status: 'done', revision: 3 })
    expect(await ben.lines(id)).toEqual(['A', 'b', 'C'])
  })
})
