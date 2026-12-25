import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import {
  agentOf,
  company,
  whomOf,
  good,
  idIn,
  joins,
  leaves,
  everybodyIn,
  makePlace,
  openOffice,
  type Caller,
  type Company,
  type Place,
} from './test-office.ts'
import type { Office } from '@office/server'

describe('sharing, approvals and the bin', () => {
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
  const give = async (who: Caller, id: string, name: string, role: string) =>
    who.approve(
      await who.send('share', { id, change: { kind: 'give', to: whomOf(acme, name), role }, changeId: who.changeId() }),
    )
  const ask = (who: Caller, id: string, change: Readonly<Record<string, unknown>>) =>
    who.send('share', { id, change, changeId: who.changeId() })

  it('P05 waits for a person when an agent restricts a file, says what it means, works once, and lets no agent share', async () => {
    const dan = await joins(office, acme, 'dan', 'viewer'),
      id = await acme.boss.note('Plan', ['x'], acme.shared),
      agent = await agentOf(acme.boss)
    for (const change of [
      { kind: 'give', to: whomOf(acme, 'dan'), role: 'editor' },
      { kind: 'remove', from: whomOf(acme, 'dan') },
    ])
      expect(await ask(agent, id, change)).toMatchObject({ refused: 'not_allowed' })
    const input = { id, change: { kind: 'restrict', on: true }, changeId: agent.changeId() },
      asked = await agent.send('share', input),
      approval = idIn(good(asked), 'approvalUrl').split('/').at(-1) ?? ''
    expect(asked).toMatchObject({ status: 'waiting_for_approval' })
    expect(
      await agent.send('decide', {
        id: approval,
        decisions: [{ item: approval, choice: 'approve' }],
        changeId: agent.changeId(),
      }),
    ).toMatchObject({ refused: 'not_allowed' })
    expect(
      await dan.send('decide', {
        id: approval,
        decisions: [{ item: approval, choice: 'approve' }],
        changeId: dan.changeId(),
      }),
    ).toMatchObject({ refused: 'not_found' })
    expect(await dan.lines(id)).toEqual(['x'])
    expect((await agent.do('fetch', { id: approval, what: 'approval' }))['approval']).toBe('waiting')
    expect(await acme.boss.approve(asked)).toMatchObject({ status: 'done' })
    expect(await dan.send('fetch', { id })).toMatchObject({ refused: 'not_found' })
    expect(await acme.boss.approve(asked)).toMatchObject({ refused: 'invalid' })
    expect(await agent.send('share', input)).toMatchObject({ status: 'done' })
    expect((await agent.do('fetch', { id: approval, what: 'approval' }))['approval']).toBe('approved')
  })
  it('P05 refuses an approval when what it would do has changed, and after 24 hours', async () => {
    const eve = await joins(office, acme, 'eve'),
      id = await acme.boss.note('Moving', ['x']),
      asked = await ask(acme.boss, id, { kind: 'give', to: whomOf(acme, 'eve'), role: 'editor' })
    await give(acme.boss, id, 'eve', 'viewer')
    expect(await acme.boss.approve(asked)).toMatchObject({ refused: 'changed_since' })
    expect(await eve.tryEdit(id, [{ edit: 'deleteLine', at: 'L1' }])).toMatchObject({ refused: 'not_allowed' })
    const late = await ask(acme.boss, id, { kind: 'give', to: whomOf(acme, 'eve'), role: 'owner' })
    await place.database.ask("update approval set ends_at = now() - interval '1 second' where state = 'waiting'")
    expect(await acme.boss.approve(late)).toMatchObject({ refused: 'invalid' })
  })
  it('P04 takes access away at once, and never from the last owner', async () => {
    const fay = await joins(office, acme, 'fay'),
      id = await acme.boss.note('Mine', ['x'])
    await give(acme.boss, id, 'fay', 'editor')
    expect(await fay.lines(id)).toEqual(['x'])
    expect(await ask(fay, id, { kind: 'give', to: everybodyIn(acme), role: 'viewer' })).toMatchObject({
      refused: 'not_allowed',
    })
    good(await acme.boss.approve(await ask(acme.boss, id, { kind: 'remove', from: whomOf(acme, 'fay') })))
    expect(await fay.send('fetch', { id })).toMatchObject({ refused: 'not_found' })
    expect(await fay.tryEdit(id, [])).toMatchObject({ refused: 'not_found' })
  })
  it('P03 lets only named people open a restricted file, also not the owners of its workspace', async () => {
    const gus = await joins(office, acme, 'gus', 'owner'),
      id = await gus.note('Pay', ['x'], acme.shared)
    expect(await acme.boss.lines(id)).toEqual(['x'])
    good(await gus.approve(await ask(gus, id, { kind: 'restrict', on: true })))
    expect(await acme.boss.send('fetch', { id })).toMatchObject({ refused: 'not_found' })
    expect((await acme.boss.do('search', { query: 'Pay' }))['results']).toEqual([])
    expect(await ask(acme.boss, id, { kind: 'restrict', on: false })).toMatchObject({ refused: 'not_found' })
  })
  it('P06 gives a copy only what its maker may see', async () => {
    const hal = await joins(office, acme, 'hal', 'viewer'),
      id = await acme.boss.note('Talk', ['slide'], acme.shared)
    await acme.boss.edit(id, [
      { edit: 'setSecret', at: 'L1', text: 'do not say this' },
      { edit: 'remark', at: 'L1', text: 'a remark' },
    ])
    const copy = idIn(await hal.do('create', { type: 'document', title: 'My copy', from: id }))
    expect([await hal.lines(copy), (await hal.read(copy, { what: 'comments' }))['comments']]).toEqual([['slide'], []])
    const own = idIn(await acme.boss.do('create', { type: 'document', title: 'Whole copy', from: id }))
    expect((await acme.boss.read(own, { what: 'comments' }))['comments']).toHaveLength(2)
    expect(await hal.send('fetch', { id: own })).toMatchObject({ refused: 'not_found' })
  })
  it('P06 lets only an owner of the first file take its notes to new readers, through any number of copies', async () => {
    const ivy = await joins(office, acme, 'ivy', 'editor'),
      id = await acme.boss.note('Origin', ['slide'], acme.shared)
    await joins(office, acme, 'jon')
    await acme.boss.edit(id, [{ edit: 'setSecret', at: 'L1', text: 'only for us' }])
    const copy = idIn(await ivy.do('create', { type: 'document', title: 'First copy', from: id })),
      second = idIn(await ivy.do('create', { type: 'document', title: 'Second copy', from: copy }))
    expect(await ask(ivy, second, { kind: 'give', to: whomOf(acme, 'jon'), role: 'editor' })).toMatchObject({
      refused: 'not_allowed',
    })
    expect(await ask(ivy, second, { kind: 'give', to: whomOf(acme, 'jon'), role: 'viewer' })).toMatchObject({
      status: 'waiting_for_approval',
    })
  })
  it('P07 moves a folder to the bin only as it was approved, and brings everything back', async () => {
    const folder = idIn(await acme.boss.do('create', { type: 'folder', title: 'Deals', in: acme.shared })),
      one = await acme.boss.note('First', ['1'], folder)
    const asked = await acme.boss.send('delete', { id: folder, changeId: acme.boss.changeId() }),
      two = await acme.boss.note('Second', ['2'], folder)
    expect(await acme.boss.approve(asked)).toMatchObject({ refused: 'changed_since' })
    expect(await acme.boss.lines(two)).toEqual(['2'])
    good(await acme.boss.approve(await acme.boss.send('delete', { id: folder, changeId: acme.boss.changeId() })))
    expect(await acme.boss.tryEdit(one, [{ edit: 'deleteLine', at: 'L1' }])).toMatchObject({ refused: 'deleted' })
    expect((await acme.boss.do('search', { query: 'Second' }))['results']).toEqual([])
    await acme.boss.do('restore', { id: folder, baseRevision: 0 })
    expect([await acme.boss.lines(one), await acme.boss.lines(two)]).toEqual([['1'], ['2']])
  })
  it('P09 ends everything of a person who is removed from the organisation', async () => {
    const kim = await joins(office, acme, 'kim', 'editor'),
      agent = await agentOf(kim),
      id = await acme.boss.note('Team file', ['x'], acme.shared)
    expect(await agent.lines(id)).toEqual(['x'])
    await leaves(office, acme, 'kim')
    for (const who of [kim, agent]) expect(await who.send('fetch', { id })).toMatchObject({ refused: 'no_session' })
  })
  it('P10 lets an agent that may only read do nothing else', async () => {
    const id = await acme.boss.note('Only read', ['x'], acme.shared),
      agent = await agentOf(acme.boss, true)
    expect(await agent.lines(id)).toEqual(['x'])
    expect(await agent.tryEdit(id, [{ edit: 'deleteLine', at: 'L1' }])).toMatchObject({ refused: 'not_allowed' })
    expect(await agent.send('create', { type: 'document', title: 'x', changeId: agent.changeId() })).toMatchObject({
      refused: 'not_allowed',
    })
  })
})
