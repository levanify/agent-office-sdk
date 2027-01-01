import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import {
  agentOf,
  anyText,
  company,
  whomOf,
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
import { Schema } from 'effect'
import { giving } from '@office/core'
import type { Office, Reply } from '@office/server'

describe('drafts and merging', () => {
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
  const start = async (who: Caller, id: string, edits: readonly Readonly<Record<string, unknown>>[]): Promise<string> =>
    idIn(await who.edit(id, edits, { draft: 'new' }), 'draft')
  const merge = (who: Caller, id: string, draft: string, more: Readonly<Record<string, unknown>> = {}) =>
    who.send('merge', { id, draft, baseRevision: 1, changeId: who.changeId(), ...more })
  const clashes = (reply: Reply) =>
    listIn(
      reply,
      'clashes',
      giving({ item: Schema.String, why: Schema.String, place: Schema.String, choices: Schema.Array(Schema.String) }),
    )

  it('E09 keeps a draft private to its author until it is sent for review', async () => {
    const lea = await joins(office, acme, 'lea', 'editor'),
      id = await acme.boss.note('Draft', ['a', 'b'], acme.shared),
      agent = await agentOf(acme.boss),
      draft = await start(agent, id, [{ edit: 'setLine', at: 'L1', to: { text: 'A' } }])
    expect([await acme.boss.lines(id), await agent.lines(id, { draft })]).toEqual([
      ['a', 'b'],
      ['A', 'b'],
    ])
    expect(await lea.send('fetch', { id, what: 'content', draft })).toMatchObject({ refused: 'not_found' })
    expect(await merge(lea, id, draft)).toMatchObject({ refused: 'not_found' })
    const look = await agent.read(id, { draft })
    await agent.do('edit', {
      id,
      draft,
      request: idIn(look, 'request'),
      seen: [idIn(look, 'seen')],
      baseRevision: 1,
      edits: [{ edit: 'insertLine', after: 'L2', line: { text: 'c' } }],
    })
    expect(await merge(agent, id, draft)).toMatchObject({ status: 'merged', revision: 2 })
    expect(await acme.boss.lines(id)).toEqual(['A', 'b', 'c'])
    expect(await merge(agent, id, draft)).toMatchObject({ refused: 'invalid' })
  })
  it('E09 combines edits of different places by itself, and takes the merge back as one change', async () => {
    const id = await acme.boss.note('Combine', ['a', 'b'], acme.shared),
      draft = await start(acme.boss, id, [{ edit: 'setLine', at: 'L2', to: { text: 'B' } }])
    await acme.boss.edit(id, [{ edit: 'insertLine', after: 'start', line: { text: 'new' } }])
    const merged = good(await merge(acme.boss, id, draft))
    expect(await acme.boss.lines(id)).toEqual(['new', 'a', 'B'])
    await acme.boss.do('undo', { of: [idIn(merged, 'change')] })
    expect(await acme.boss.lines(id)).toEqual(['new', 'a', 'b'])
  })
  it('E10 makes two different numbers a question for a person, and merges nothing until it is answered', async () => {
    const id = await acme.boss.note('Numbers', [10, 20], acme.shared),
      agent = await agentOf(acme.boss),
      draft = await start(agent, id, [{ edit: 'setLine', at: 'L1', to: { number: 11 } }])
    const mia = await joins(office, acme, 'mia', 'editor')
    await mia.edit(id, [{ edit: 'setLine', at: 'L1', to: { number: 12 } }])
    expect(await merge(agent, id, draft)).toMatchObject({ status: 'needs_review' })
    expect(await acme.boss.lines(id)).toEqual(['12', '20'])
    const items = clashes(await mia.do('fetch', { id, what: 'draft', draft })),
      line = items.find((i) => i.place === 'L1'),
      total = items.find((i) => i.place === 'total' && 'merged' in i)
    const typed = (value: string) => ({ state: 'typed', value }),
      came = (value: number) => ({ state: 'calculated', value })
    expect(line).toMatchObject({
      before: typed('10'),
      main: typed('12'),
      draft: typed('11'),
      changedBy: 'mia',
      changedAt: anyText(),
      choices: ['main', 'draft'],
    })
    expect(total).toMatchObject({
      before: came(30),
      main: came(32),
      draft: came(31),
      merged: came(31),
      changedBy: 'mia',
      choices: ['draft'],
    })
    expect((await mia.do('fetch', { id, what: 'draft', draft }))['title']).toBe('Numbers')
    expect(
      await mia.send('decide', {
        id: draft,
        decisions: [{ item: total?.item ?? '', choice: 'main' }],
        changeId: mia.changeId(),
      }),
    ).toMatchObject({ refused: 'invalid' })
    expect(
      await agent.send('decide', {
        id: draft,
        decisions: [{ item: line?.item ?? '', choice: 'draft' }],
        changeId: agent.changeId(),
      }),
    ).toMatchObject({ status: 'suggested' })
    await mia.do('decide', { id: draft, decisions: [{ item: line?.item ?? '', choice: 'draft' }] })
    expect(await merge(agent, id, draft)).toMatchObject({ status: 'needs_review' })
    for (const i of clashes(await mia.do('fetch', { id, what: 'draft', draft })))
      if (i.item !== line?.item) await mia.do('decide', { id: draft, decisions: [{ item: i.item, choice: 'draft' }] })
    expect(await merge(mia, id, draft)).toMatchObject({ status: 'merged' })
    expect(await acme.boss.lines(id)).toEqual(['11', '20'])
  })
  it('E10 E14 asks again when a number changes after it was decided', async () => {
    const id = await acme.boss.note('Again', [1], acme.shared),
      draft = await start(acme.boss, id, [{ edit: 'setLine', at: 'L1', to: { number: 2 } }]),
      noa = await joins(office, acme, 'noa', 'editor')
    await noa.edit(id, [{ edit: 'setLine', at: 'L1', to: { number: 3 } }])
    await merge(acme.boss, id, draft)
    for (const i of clashes(await acme.boss.do('fetch', { id, what: 'draft', draft })))
      await acme.boss.do('decide', {
        id: draft,
        decisions: [{ item: i.item, choice: i.place === 'total' ? 'draft' : 'main' }],
      })
    await noa.edit(id, [{ edit: 'setLine', at: 'L1', to: { number: 4 } }])
    expect(await merge(acme.boss, id, draft)).toMatchObject({ status: 'needs_review' })
    for (const i of clashes(await acme.boss.do('fetch', { id, what: 'draft', draft })))
      await acme.boss.do('decide', {
        id: draft,
        decisions: [{ item: i.item, choice: i.place === 'total' ? 'draft' : 'main' }],
      })
    await merge(acme.boss, id, draft)
    expect(await acme.boss.lines(id)).toEqual(['4'])
  })
  it('E14 merges a draft over two files together, or neither', async () => {
    const one = await acme.boss.note('Model', [1], acme.shared),
      two = await acme.boss.note('Deck', ['t'], acme.shared),
      draft = await start(acme.boss, one, [{ edit: 'setLine', at: 'L1', to: { number: 5 } }])
    await acme.boss.edit(two, [{ edit: 'setLine', at: 'L1', to: { text: 'T' } }], { draft, baseRevision: 0 })
    const oli = await joins(office, acme, 'oli', 'editor')
    await oli.edit(two, [{ edit: 'setLine', at: 'L1', to: { text: 'O' } }])
    expect(await merge(acme.boss, one, draft)).toMatchObject({ status: 'needs_review' })
    expect([await acme.boss.lines(one), await acme.boss.lines(two)]).toEqual([['1'], ['O']])
    for (const i of clashes(await acme.boss.do('fetch', { id: two, what: 'draft', draft })))
      await acme.boss.do('decide', { id: draft, decisions: [{ item: i.item, choice: 'draft' }] })
    const merged = good(await merge(acme.boss, one, draft))
    expect([await acme.boss.lines(one), await acme.boss.lines(two)]).toEqual([['5'], ['T']])
    await acme.boss.do('undo', { of: [idIn(merged, 'change')] })
    expect([await acme.boss.lines(one), await acme.boss.lines(two)]).toEqual([['1'], ['O']])
  })
  it('L03 places a number of another file, says when it goes out of date, and asks before showing it to people who cannot open the source', async () => {
    const pia = await joins(office, acme, 'pia', 'viewer'),
      source = await acme.boss.note('Secret model', [40, 2]),
      deck = await acme.boss.note('Open deck', ['Revenue'], acme.shared),
      agent = await agentOf(acme.boss)
    const asked = await agent.tryEdit(deck, [
      { edit: 'insertLine', after: 'L1', line: { from: source, address: 'total' } },
    ])
    expect(asked).toMatchObject({ status: 'waiting_for_approval' })
    expect(await pia.lines(deck)).toEqual(['Revenue'])
    expect(await acme.boss.approve(asked)).toMatchObject({ status: 'done' })
    expect(await pia.lines(deck)).toEqual(['Revenue', '42'])
    const trace = async (who: Caller) => {
      await office.care.run()
      return listIn(await who.do('fetch', { id: deck, what: 'trace' }), 'sources', Schema.Unknown).at(-1)
    }
    expect(await trace(acme.boss)).toMatchObject({ state: 'current', from: 'total in "Secret model"' })
    expect(await trace(pia)).toMatchObject({ state: 'not_visible_to_you', from: 'Another file that you cannot open' })
    await acme.boss.edit(source, [{ edit: 'setLine', at: 'L1', to: { number: 50 } }])
    expect(await trace(acme.boss)).toMatchObject({ state: 'changed' })
    expect(await pia.lines(deck)).toEqual(['Revenue', '42'])
    const again = await agent.tryEdit(deck, [{ edit: 'setLine', at: 'L2', to: { from: source, address: 'total' } }])
    expect(again).toMatchObject({ status: 'waiting_for_approval' })
    await acme.boss.edit(source, [{ edit: 'setLine', at: 'L1', to: { number: 60 } }])
    expect(await acme.boss.approve(again)).toMatchObject({ refused: 'changed_since' })
    expect(await pia.lines(deck)).toEqual(['Revenue', '42'])
    good(await acme.boss.approve(await acme.boss.send('delete', { id: source, changeId: acme.boss.changeId() })))
    expect(await trace(acme.boss)).toMatchObject({ state: 'gone' })
  })
  it.each(['total first', 'other file first'])(
    'K34 refuses a sentence when the request was shown two totals and nothing settles which one it used, %s',
    async (order) => {
      const source = await acme.boss.note(`Total, ${order}`, [200], acme.shared),
        target = await acme.boss.note(`Sentence, ${order}`, ['x'], acme.shared),
        agent = await agentOf(acme.boss),
        kai = await joins(office, acme, `kai.${order.slice(0, 5)}`, 'editor')
      const total = (to: number): Promise<Reply> =>
          kai.edit(source, [{ edit: 'setLine', at: 'L1', to: { number: to } }]),
        look = await agent.read(source),
        request = idIn(look, 'request'),
        first = idIn(look, 'seen')
      await total(240)
      const read = (id: string, seen: readonly string[] | undefined) => (): Promise<Reply> =>
          agent.do('fetch', { id, what: 'content', request, ...(seen === undefined ? {} : { seen }) }),
        calls = [read(source, [first]), read(target, [first])]
      const [one, two] = await Promise.all(
          (order === 'total first' ? calls : calls.toReversed()).map((call) => call()),
        ),
        [again, other] = order === 'total first' ? [one, two] : [two, one]
      if (again === undefined || other === undefined) throw new Error('A reply is missing')
      const write = (seen: readonly string[], text = 'Total is 200') =>
        agent.send('edit', {
          id: target,
          request,
          seen,
          baseRevision: numberIn(other),
          edits: [{ edit: 'setLine', at: 'L1', to: { text } }],
          changeId: agent.changeId(),
        })
      const late = idIn(other, 'seen'),
        newest = idIn(again, 'seen'),
        apart = idIn(await read(source, undefined)(), 'seen'),
        unsettled = [[late], [first, late], [late, first], [late, apart], [apart, first]]
      for (const seen of unsettled)
        expect(await write(seen)).toMatchObject({ refused: 'changed_since', message: saying('twice') })
      await total(200)
      for (const seen of unsettled) expect(await write(seen)).toMatchObject({ refused: 'changed_since' })
      await total(240)
      expect(await acme.boss.lines(target)).toEqual(['x'])
      expect(await write([late, newest], 'Total is 240')).toMatchObject({ status: 'done' })
    },
  )
  it('T03 refuses to rest on a number of another file that has changed since it was read', async () => {
    const source = await acme.boss.note('Read first', [1], acme.shared),
      target = await acme.boss.note('Write next', ['x'], acme.shared),
      agent = await agentOf(acme.boss),
      ray = await joins(office, acme, 'ray', 'editor')
    const look = await agent.read(source),
      request = idIn(look, 'request'),
      other = await agent.do('fetch', { id: target, what: 'content', request, seen: [idIn(look, 'seen')] })
    await ray.edit(source, [{ edit: 'setLine', at: 'L1', to: { number: 2 } }])
    const edit = {
      id: target,
      request,
      seen: [idIn(other, 'seen')],
      baseRevision: numberIn(other),
      edits: [{ edit: 'setLine', at: 'L1', to: { text: 'it is 1' } }],
    }
    expect(await agent.send('edit', { ...edit, changeId: agent.changeId() })).toMatchObject({
      refused: 'changed_since',
      message: saying('L1'),
    })
    const narrow = await agent.send('edit', { ...edit, changeId: agent.changeId(), reliedOn: [idIn(other, 'seen')] })
    expect(narrow).toMatchObject({ status: 'done', alsoChanged: [{ id: source, place: 'L1' }] })
    expect(await agent.send('edit', { ...edit, seen: ['q_other.1'], changeId: agent.changeId() })).toMatchObject({
      refused: 'other_request',
    })
    expect(await agent.send('edit', { ...edit, seen: [`${request}.99`], changeId: agent.changeId() })).toMatchObject({
      refused: 'other_request',
    })
    expect(whomOf(acme, 'boss')).toContain(acme.id)
  })
})
