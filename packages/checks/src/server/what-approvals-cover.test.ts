import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { Schema } from 'effect'
import { giving, isRefusal, type ActionName } from '@office/core'
import type { Office, Reply } from '@office/server'
import {
  agentOf,
  company,
  whomOf,
  good,
  idIn,
  joins,
  listIn,
  makePlace,
  openOffice,
  type Caller,
  type Company,
  type Place,
} from './test-office.ts'

describe('what an approval covers, and what it answers', () => {
  let place: Place, office: Office, acme: Company, mia: Caller
  beforeAll(async () => {
    place = await makePlace()
    office = openOffice(place)
    acme = await company(office, 'acme')
    mia = await joins(office, acme, 'mia', 'editor')
  }, 60_000)
  afterAll(async () => {
    await office.close()
    await place.drop()
  })
  const shows = (at: string, from: string) => ({ edit: 'setLine', at, to: { from, address: 'total' } }),
    says = (at: string, text: string) => ({ edit: 'setLine', at, to: { text } })
  const undoes = (who: Caller, of: readonly string[]) => who.send('undo', { of, changeId: who.changeId() })
  const linked = async (title: string): Promise<{ readonly deck: string; readonly changes: readonly string[] }> => {
    const { boss } = acme,
      one = await boss.note(`${title}, secret one`, [41]),
      two = await boss.note(`${title}, secret two`, [42]),
      deck = await boss.note(title, ['a', 'b'], acme.shared)
    for (const [at, from] of [
      ['L1', one],
      ['L2', two],
    ] as const)
      good(await boss.approve(await boss.edit(deck, [shows(at, from)])))
    return {
      deck,
      changes: [
        idIn(await boss.edit(deck, [says('L1', 'x')]), 'change'),
        idIn(await boss.edit(deck, [says('L2', 'y')]), 'change'),
      ],
    }
  }

  it('T16 bins nothing that somebody has written in since the person was asked', async () => {
    const { boss } = acme,
      agent = await agentOf(boss),
      made = await agent.do('create', { type: 'document', title: 'Filled later', in: acme.shared }),
      id = idIn(made),
      asked = await undoes(agent, [idIn(made, 'request')])
    expect(asked).toMatchObject({ status: 'waiting_for_approval' })
    await mia.edit(id, [{ edit: 'insertLine', after: 'start', line: { text: 'much work' } }])
    expect(await boss.approve(asked)).toMatchObject({ refused: 'changed_since' })
    expect(await mia.lines(id)).toEqual(['much work'])
    expect(await boss.approve(await undoes(agent, [idIn(made, 'change')]))).toMatchObject({ status: 'done' })
    expect(await mia.tryEdit(id, [says('L1', 'x')])).toMatchObject({ refused: 'not_found' })
  })
  it('T16 adds nothing to a request that was taken back while the person was asked', async () => {
    const { boss } = acme,
      agent = await agentOf(boss),
      secret = await boss.note('Secret for later', [7]),
      deck = await boss.note('Taken back', ['a', 'b'], acme.shared)
    const one = await agent.edit(deck, [says('L1', 'A')]),
      request = idIn(one, 'request'),
      changeId = agent.changeId(),
      wish = { id: deck, request, seen: [idIn(one, 'seen')], baseRevision: 2, edits: [shows('L2', secret)], changeId },
      asked = good(await agent.send('edit', wish))
    expect(asked).toMatchObject({ status: 'waiting_for_approval' })
    good(await undoes(boss, [request]))
    expect(
      await agent.do('fetch', { id: idIn(asked, 'approvalUrl').split('/').at(-1) ?? '', what: 'approval' }),
    ).toMatchObject({ approval: 'withdrawn' })
    expect(await boss.approve(asked)).toMatchObject({ refused: 'invalid' })
    expect(await agent.send('edit', wish)).toMatchObject({ refused: 'request_closed' })
    expect(await boss.lines(deck)).toEqual(['a', 'b'])
  })
  it('T16 asks once for everything that one undo would show, and does all of it', async () => {
    const { deck, changes } = await linked('Two numbers'),
      agent = await agentOf(acme.boss),
      asked = await undoes(agent, changes)
    expect(asked).toMatchObject({ status: 'waiting_for_approval' })
    expect(await mia.lines(deck)).toEqual(['x', 'y'])
    expect(await acme.boss.approve(asked)).toMatchObject({ status: 'done' })
    expect(await mia.lines(deck)).toEqual(['41', '42'])
  })
  it('T16 asks once for an undo over two files', async () => {
    const one = await linked('Both, first'),
      two = await linked('Both, second'),
      agent = await agentOf(acme.boss),
      asked = await undoes(agent, [...one.changes, ...two.changes])
    expect(await acme.boss.approve(asked)).toMatchObject({ status: 'done' })
    expect([await mia.lines(one.deck), await mia.lines(two.deck)]).toEqual([
      ['41', '42'],
      ['41', '42'],
    ])
  })
  it('T16 makes the draft that a person said yes to, when an undo meets the work of others', async () => {
    const { deck, changes } = await linked('Undo to review'),
      { boss } = acme,
      agent = await agentOf(boss)
    await mia.edit(deck, [says('L1', 'of mia')])
    const wish = { of: changes, changeId: agent.changeId() },
      asked = good(await agent.send('undo', wish))
    expect(asked).toMatchObject({ status: 'waiting_for_approval' })
    expect(await boss.approve(asked)).toMatchObject({ status: 'done' })
    expect(await mia.lines(deck)).toEqual(['of mia', 'y'])
    const done = good(await agent.send('undo', wish))
    expect(done).toMatchObject({ status: 'needs_review' })
    expect(idIn(done, 'reviewUrl')).toContain(deck)
  })
  it('T16 gives the address to approve a merge at, and merges after the person said yes', async () => {
    const { boss } = acme,
      agent = await agentOf(boss),
      one = await boss.note('Merge secret', [5]),
      two = await boss.note('Merge secret too', [6]),
      deck = await boss.note('Merged deck', ['a'], acme.shared),
      other = await boss.note('Merged notes', ['b'], acme.shared)
    const draft = idIn(await agent.edit(deck, [shows('L1', one)], { draft: 'new' }), 'draft')
    await agent.edit(other, [shows('L1', two)], { draft, baseRevision: 0 })
    const wish = { id: deck, draft, baseRevision: 1, changeId: agent.changeId() },
      asked = good(await agent.send('merge', wish))
    expect(asked).toMatchObject({ status: 'waiting_for_approval' })
    expect(await mia.lines(deck)).toEqual(['a'])
    expect(await boss.approve(asked)).toMatchObject({ status: 'done' })
    expect([await mia.lines(deck), await mia.lines(other)]).toEqual([['5'], ['6']])
    expect(await agent.send('merge', wish)).toMatchObject({ status: 'merged', revision: 2 })
  })
  it('T16 answers the same when a call that waits for a person is sent again', async () => {
    const { boss } = acme,
      agent = await agentOf(boss),
      { deck, changes } = await linked('Asked twice'),
      secret = await boss.note('Asked twice, third', [9]),
      made = await agent.do('create', { type: 'document', title: 'Made and taken back', in: acme.shared }),
      look = await agent.read(deck)
    const draft = idIn(await agent.edit(deck, [shows('L1', secret)], { draft: 'new' }), 'draft')
    const wishes: readonly (readonly [ActionName, Readonly<Record<string, unknown>>])[] = [
      ['delete', { id: deck }],
      ['share', { id: deck, change: { kind: 'restrict', on: true } }],
      ['undo', { of: changes }],
      ['undo', { of: [idIn(made, 'change')] }],
      ['restore', { id: deck, revision: 3, baseRevision: 5 }],
      ['merge', { id: deck, draft, baseRevision: 5 }],
      [
        'edit',
        {
          id: deck,
          request: idIn(look, 'request'),
          seen: [idIn(look, 'seen')],
          baseRevision: 5,
          edits: [shows('L1', secret)],
        },
      ],
    ]
    for (const [name, wish] of wishes) {
      const changeId = agent.changeId(),
        answers: Reply[] = []
      for (const _ of [1, 2]) {
        const reply = await agent.send(name, { ...wish, changeId })
        if (isRefusal(reply)) throw new Error(`${name}: ${reply.message}`)
        const { request: __, seen: ___, ...rest } = reply
        answers.push(rest)
      }
      expect([name, answers[0]]).toMatchObject([name, { status: 'waiting_for_approval' }])
      expect([name, answers[1]]).toEqual([name, answers[0]])
    }
  })
  it('E09 takes no decision on a clash that has changed since the page was shown', async () => {
    const { boss } = acme,
      id = await boss.note('Old page', [1], acme.shared),
      draft = idIn(await boss.edit(id, [{ edit: 'setLine', at: 'L1', to: { number: 3 } }], { draft: 'new' }), 'draft'),
      Clash = giving({ item: Schema.String, place: Schema.String })
    const clashes = async () => listIn(await mia.do('fetch', { id, what: 'draft', draft }), 'clashes', Clash),
      merge = () => boss.do('merge', { id, draft, baseRevision: 1 })
    await mia.edit(id, [{ edit: 'setLine', at: 'L1', to: { number: 2 } }])
    expect(await merge()).toMatchObject({ status: 'needs_review' })
    const old = await clashes()
    await merge()
    expect(await clashes()).toEqual(old)
    await mia.edit(id, [{ edit: 'setLine', at: 'L1', to: { number: 4 } }])
    await merge()
    for (const { item } of old)
      expect(
        await mia.send('decide', { id: draft, decisions: [{ item, choice: 'draft' }], changeId: mia.changeId() }),
      ).toMatchObject({ refused: 'changed_since' })
    expect(await merge()).toMatchObject({ status: 'needs_review' })
    for (const { item } of await clashes())
      await mia.do('decide', { id: draft, decisions: [{ item, choice: 'draft' }] })
    expect(await merge()).toMatchObject({ status: 'merged' })
    expect(whomOf(acme, 'mia')).toContain(acme.id)
  })
})
