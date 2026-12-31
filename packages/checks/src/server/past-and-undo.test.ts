import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { Schema } from 'effect'
import { giving } from '@office/core'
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
  type Caller,
  type Company,
  type Place,
} from './test-office.ts'
import type { Office, Reply } from '@office/server'

describe('history, undo and restore', () => {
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
  const { read, set } = {
    read: (id: string) => acme.boss.lines(id),
    set: (id: string, at: string, text: string) => acme.boss.edit(id, [{ edit: 'setLine', at, to: { text } }]),
  }

  it('T09 takes back one change from the middle, and leaves later ones alone', async () => {
    const id = await acme.boss.note('Middle', ['a', 'b'], acme.shared),
      first = await set(id, 'L1', 'A')
    await set(id, 'L2', 'B')
    expect(await acme.boss.do('undo', { of: [idIn(first, 'change')] })).toMatchObject({ status: 'done' })
    expect(await read(id)).toEqual(['a', 'B'])
    expect(await acme.boss.send('undo', { of: [idIn(first, 'change')], changeId: acme.boss.changeId() })).toMatchObject(
      { refused: 'invalid' },
    )
  })
  it('T09 takes back an undo, and then the change is there again', async () => {
    const id = await acme.boss.note('Twice', ['a'], acme.shared),
      change = await set(id, 'L1', 'A'),
      back = await acme.boss.do('undo', { of: [idIn(change, 'change')] })
    expect(await read(id)).toEqual(['a'])
    const again = await acme.boss.do('undo', { of: [idIn(back, 'change')] })
    expect(await read(id)).toEqual(['A'])
    await acme.boss.do('undo', { of: [idIn(again, 'change')] })
    expect(await read(id)).toEqual(['a'])
  })
  const Clashes = giving({ item: Schema.String, place: Schema.String }),
    typed = (value: string) => ({ state: 'typed', value })
  const draftIn = (reply: Reply): string => new URL(idIn(reply, 'reviewUrl')).searchParams.get('draft') ?? ''
  const clashesOf = async (who: Caller, id: string, draft: string) =>
    listIn(await who.do('fetch', { id, what: 'draft', draft }), 'clashes', Clashes)
  it('T10 gives a draft to decide on when somebody has built on the place since', async () => {
    const bob = await joins(office, acme, 'bob', 'editor'),
      id = await acme.boss.note('Built on', ['a', 'b'], acme.shared),
      mine = await acme.boss.edit(id, [
        { edit: 'setLine', at: 'L1', to: { text: 'A' } },
        { edit: 'setLine', at: 'L2', to: { text: 'B' } },
      ])
    await bob.edit(id, [{ edit: 'setLine', at: 'L1', to: { text: 'bob' } }])
    const changeId = acme.boss.changeId(),
      ask = { of: [idIn(mine, 'change')], changeId },
      undone = good(await acme.boss.send('undo', ask)),
      draft = draftIn(undone)
    expect(undone).toMatchObject({ status: 'needs_review' })
    expect(draftIn(good(await acme.boss.send('undo', ask)))).toBe(draft)
    expect(await read(id)).toEqual(['bob', 'B'])
    const [clash, ...more] = await clashesOf(acme.boss, id, draft)
    expect(more).toEqual([])
    expect(clash).toMatchObject({
      place: 'L1',
      before: typed('A'),
      main: typed('bob'),
      draft: typed('a'),
      changedBy: 'bob',
      choices: ['main', 'draft'],
    })
    await bob.do('decide', { id: draft, decisions: [{ item: clash?.item ?? '', choice: 'main' }] })
    expect(await acme.boss.do('merge', { id, draft, baseRevision: 3 })).toMatchObject({ status: 'merged' })
    expect(await read(id)).toEqual(['bob', 'b'])
  })
  it('T10 lets the person take it back over the work of others, and take that back too', async () => {
    const abe = await joins(office, acme, 'abe', 'editor'),
      id = await acme.boss.note('Over it', ['a'], acme.shared),
      mine = await set(id, 'L1', 'A')
    await abe.edit(id, [{ edit: 'setLine', at: 'L1', to: { text: 'abe' } }])
    const draft = draftIn(await acme.boss.do('undo', { of: [idIn(mine, 'change')] }))
    for (const { item } of await clashesOf(acme.boss, id, draft))
      await acme.boss.do('decide', { id: draft, decisions: [{ item, choice: 'draft' }] })
    const merged = await acme.boss.do('merge', { id, draft, baseRevision: 3 })
    expect(await read(id)).toEqual(['a'])
    await acme.boss.do('undo', { of: [idIn(merged, 'change')] })
    expect(await read(id)).toEqual(['abe'])
  })
  it('T11 E20 takes back everything one request did in several files, or nothing at all', async () => {
    const one = await acme.boss.note('One', ['a'], acme.shared),
      two = await acme.boss.note('Two', ['x'], acme.shared),
      agent = await agentOf(acme.boss)
    const seen1 = await agent.read(one),
      request = idIn(seen1, 'request'),
      seen2 = await agent.do('fetch', { id: two, what: 'content', request, seen: [idIn(seen1, 'seen')] })
    const send = (id: string, seen: string, base: number, to: string) =>
      agent.do('edit', {
        id,
        request,
        seen: [seen],
        baseRevision: base,
        edits: [{ edit: 'setLine', at: 'L1', to: { text: to } }],
      })
    const r1 = await send(one, idIn(seen2, 'seen'), 1, 'A'),
      r2 = await send(two, idIn(r1, 'seen'), 1, 'X')
    await send(one, idIn(r2, 'seen'), 2, 'AA')
    const undone = await acme.boss.do('undo', { of: [request] })
    expect([await read(one), await read(two)]).toEqual([['a'], ['x']])
    expect(
      await agent.send('edit', {
        id: one,
        request,
        seen: [idIn(r2, 'seen')],
        baseRevision: 5,
        changeId: agent.changeId(),
        edits: [{ edit: 'deleteLine', at: 'L1' }],
      }),
    ).toMatchObject({ refused: 'request_closed' })
    await acme.boss.do('undo', { of: [idIn(undone, 'change')] })
    expect([await read(one), await read(two)]).toEqual([['AA'], ['X']])
    await set(two, 'L1', 'mine')
    expect(
      await acme.boss.send('undo', { of: [idIn(undone, 'change')], changeId: acme.boss.changeId() }),
    ).toMatchObject({ refused: 'invalid' })
    const third = await agent.read(one),
      next = idIn(third, 'request'),
      e1 = await agent.edit(one, [{ edit: 'setLine', at: 'L1', to: { text: 'n' } }], {
        request: next,
        seen: [idIn(third, 'seen')],
      })
    const fourth = await agent.do('fetch', { id: two, what: 'content', request: next, seen: [idIn(e1, 'seen')] })
    await agent.do('edit', {
      id: two,
      request: next,
      seen: [idIn(fourth, 'seen')],
      baseRevision: numberIn(fourth),
      edits: [{ edit: 'setLine', at: 'L1', to: { text: 'm' } }],
    })
    await set(two, 'L1', 'later')
    const boss2 = await joins(office, acme, 'cleo', 'editor')
    await boss2.edit(two, [{ edit: 'setLine', at: 'L1', to: { text: 'cleo' } }])
    const draft = draftIn(await acme.boss.do('undo', { of: [next] }))
    expect([await read(one), await read(two)]).toEqual([['n'], ['cleo']])
    expect(
      await agent.send('edit', {
        id: one,
        request: next,
        seen: [idIn(e1, 'seen')],
        baseRevision: 5,
        changeId: agent.changeId(),
        edits: [{ edit: 'deleteLine', at: 'L1' }],
      }),
    ).toMatchObject({ refused: 'request_closed' })
    expect(await clashesOf(acme.boss, one, draft)).toEqual([])
    for (const { item } of await clashesOf(acme.boss, two, draft))
      await acme.boss.do('decide', { id: draft, decisions: [{ item, choice: 'draft' }] })
    expect(await acme.boss.do('merge', { id: one, draft, baseRevision: 5 })).toMatchObject({ status: 'merged' })
    expect([await read(one), await read(two)]).toEqual([['AA'], ['mine']])
  })
  it('T08 shows who changed what and when, compares two versions, and goes back to one', async () => {
    const id = await acme.boss.note('Past', ['a', 'b'], acme.shared)
    await set(id, 'L1', 'A')
    await acme.boss.edit(id, [{ edit: 'deleteLine', at: 'L2' }])
    const history = await acme.boss.do('fetch', { id, what: 'history' })
    expect(history['changes']).toMatchObject([
      { revision: 3, by: 'boss', says: 'deleteLine L2', via: 'web' },
      { revision: 2 },
      { revision: 1 },
    ])
    expect((await acme.boss.do('fetch', { id, what: 'comparison', since: 1 }))['differences']).toEqual([
      { place: 'L1', textBefore: 'a', textAfter: 'A' },
      { place: 'L2', textBefore: 'b' },
    ])
    expect(await acme.boss.lines(id, { revision: 1 })).toEqual(['a', 'b'])
    expect(
      await acme.boss.send('restore', { id, revision: 1, baseRevision: 2, changeId: acme.boss.changeId() }),
    ).toMatchObject({ refused: 'changed_since' })
    const back = await acme.boss.do('restore', { id, revision: 1, baseRevision: 3 })
    expect([await read(id), numberIn(back)]).toEqual([['a', 'b'], 4])
    await acme.boss.do('undo', { of: [idIn(back, 'change')] })
    expect(await read(id)).toEqual(['A'])
  })
  it('T08 keeps history, old versions and comparisons from viewers and commenters', async () => {
    const id = await acme.boss.note('Closed past', ['secret plan'], acme.shared),
      vic = await joins(office, acme, 'vic', 'viewer')
    await set(id, 'L1', 'public')
    for (const ask of [
      { what: 'history' },
      { what: 'comparison', since: 1 },
      { what: 'content', revision: 1 },
      { what: 'comments' },
    ])
      expect(await vic.send('fetch', { id, ...ask })).toMatchObject({ refused: 'not_allowed' })
    expect(await vic.lines(id)).toEqual(['public'])
    expect(await vic.tryEdit(id, [{ edit: 'setLine', at: 'L1', to: { text: 'x' } }])).toMatchObject({
      refused: 'not_allowed',
    })
  })
  it('T11 E20 asks a person before an undo throws away a file that the request made', async () => {
    const agent = await agentOf(acme.boss),
      made = await agent.do('create', { type: 'document', title: 'By the agent', in: acme.shared }),
      id = idIn(made)
    const undo = await agent.do('undo', { of: [idIn(made, 'request')] })
    expect(undo).toMatchObject({ status: 'waiting_for_approval' })
    expect(await acme.boss.lines(id)).toEqual([])
    expect(await acme.boss.approve(undo)).toMatchObject({ status: 'done' })
    expect((await acme.boss.do('fetch', { id: acme.shared, what: 'items', place: 'bin' }))['items']).toMatchObject([
      { id },
    ])
    expect(await acme.boss.do('restore', { id, baseRevision: 0 })).toMatchObject({ status: 'done' })
  })
})
