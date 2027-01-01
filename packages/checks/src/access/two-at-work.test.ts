import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { Schema } from 'effect'
import { isRefusal } from '@office/core'
import {
  agentOf,
  company,
  good,
  idIn,
  listIn,
  joins,
  peopleOf,
  comesIn,
  personIn,
  leaves,
  type Caller,
  type Company,
} from '../server/test-office.ts'
import { goesLive } from '../server/live-person.ts'
import { bytesAt } from './marked-files.ts'
import { realOffice, type RealOffice } from './office-with-real-files.ts'

const Hit = Schema.Struct({ id: Schema.String }),
  Cells = Schema.Array(Schema.Array(Schema.Unknown))
describe('two organisations at work on one server in the same moment', () => {
  let its: RealOffice, acme: Company, rival: Company
  beforeAll(async () => {
    its = await realOffice()
    acme = await company(its.office, 'acme')
    rival = await company(its.office, 'rival')
  }, 60_000)
  afterAll(async () => {
    await its.close()
  })

  it('O02 P06 never mixes two files with the same addresses, nor what is found, shown, sent or calculated for two organisations', async () => {
    const numbers = new Map([
        [acme, 1_000_000],
        [rival, 7_000_000],
      ]),
      wrong: unknown[] = [],
      lives: ReturnType<typeof goesLive>[] = []
    const works = async (one: Company, base: number): Promise<void> => {
      const { boss } = one,
        mark = `mark${base}`,
        where = 'Sheet1!A1:C1',
        others = [...numbers.values()].filter((n) => n !== base).map(String),
        foreign = (text: string): boolean =>
          others.some((o) => text.includes(o.slice(0, 4)) || text.includes(`mark${o}`))
      const id = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Model', in: one.shared })),
        live = goesLive(its.office, boss, id)
      await live.next('welcome')
      lives.push(live)
      const look = (what: string, turn: number, text: string): void => {
        if (foreign(text)) wrong.push([base, turn, what])
      }
      for (let turn = 0; turn < 12; turn++) {
        its.clock.passes(1_500)
        const value = base + turn
        await boss.edit(id, [{ edit: 'setCells', at: 'Sheet1!A1', values: [[mark, value, '=B1*2']] }])
        const [read, found, traced, picture, csv] = await Promise.all([
          boss.read(id, { place: where }),
          boss.do('search', { query: 'Model' }),
          boss.do('fetch', { id, what: 'trace', place: 'Sheet1!C1' }),
          boss.do('fetch', { id, what: 'picture', place: 'Sheet1' }),
          boss.do('download', { id, format: 'csv', place: 'Sheet1' }),
        ])
        for (const [what, reply] of Object.entries({ read, found, traced })) look(what, turn, JSON.stringify(reply))
        expect(Schema.decodeUnknownSync(Cells)(read['cells'])[0]).toMatchObject([{}, { value }, { value: value * 2 }])
        expect(listIn(found, 'results', Hit).map((h) => h.id)).toEqual([
          ...new Set(listIn(found, 'results', Hit).map(() => id)),
        ])
        expect(new TextDecoder().decode(await bytesAt(csv))).toContain(`${mark},${value},${value * 2}`)
        expect(String(picture['picture']).length).toBeGreaterThan(100)
      }
      look('live', 12, JSON.stringify(live.heard))
      expect(live.heard.filter((m) => m.kind === 'changed').length).toBeGreaterThan(10)
      expect(listIn(await boss.do('search', { query: mark }), 'results', Hit).map((h) => h.id)).toEqual([id])
      expect((await boss.do('search', { query: `mark${others[0] ?? ''}` }))['results']).toEqual([])
    }
    await Promise.all([...numbers].map(([one, base]) => works(one, base)))
    for (const live of lives) live.leave()
    expect(wrong).toEqual([])
    expect(its.noted).toEqual([])
  }, 120_000)
  it('O02 says nothing to one organisation about the open files, people and files of the other', async () => {
    const id = await newBook(acme.boss, 'Open'),
      there = goesLive(its.office, acme.boss, id),
      welcome = await there.next('welcome'),
      stranger = goesLive(its.office, rival.boss, id)
    expect(welcome.people).toHaveLength(1)
    expect(await stranger.next('closed')).toEqual({ kind: 'closed', why: 'no_access' })
    expect(there.heard.filter((m) => m.kind === 'people')).toEqual([])
    there.leave()
  })
  it('O04 keeps what a person sees in one organisation out of the other, also in search and with an agent of the first', async () => {
    const ann = await joins(its.office, acme, 'ann', 'editor'),
      mine = await newBook(ann, 'Of acme quokka'),
      agent = await agentOf(ann)
    peopleOf(its.office).join(personIn(acme, 'ann'), rival.id)
    const there = comesIn(its.office, personIn(acme, 'ann'), rival.id)
    const other = await newBook(there, 'Of rival quokka'),
      seenBy = async (who: Caller): Promise<readonly string[]> =>
        listIn(await who.do('search', { query: 'quokka' }), 'results', Hit).map((h) => h.id)
    expect([await seenBy(ann), await seenBy(agent), await seenBy(there)]).toEqual([[mine], [mine], [other]])
    for (const [who, id] of [
      [ann, other],
      [agent, other],
      [there, mine],
    ] as const)
      expect(await who.send('fetch', { id })).toMatchObject({ refused: 'not_found' })
    const waits = good(await agent.send('delete', { id: mine, changeId: agent.changeId() })),
      approval = idIn(waits, 'approvalUrl').split('/').at(-1) ?? ''
    expect(
      await there.send('decide', {
        id: approval,
        decisions: [{ item: approval, choice: 'approve' }],
        changeId: there.changeId(),
      }),
    ).toMatchObject({ refused: 'not_found' })
    await leaves(its.office, acme, 'ann')
    for (const who of [ann, agent])
      expect(await who.send('fetch', { id: mine })).toMatchObject({ refused: 'no_session' })
    expect(
      await ann.send('decide', {
        id: approval,
        decisions: [{ item: approval, choice: 'approve' }],
        changeId: ann.changeId(),
      }),
    ).toMatchObject({ refused: 'no_session' })
    expect(await seenBy(there)).toEqual([other])
    expect(isRefusal(await acme.boss.send('fetch', { id: other }))).toBe(true)
  }, 60_000)
})
const newBook = async (who: Caller, title: string): Promise<string> =>
  idIn(await who.do('create', { type: 'spreadsheet', title }))
