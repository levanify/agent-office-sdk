import { randomUUID } from 'node:crypto'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { Schema } from 'effect'
import type { Office } from '@office/server'
import { changing, goesLive, links, LivePerson, overTheWire, puts, remarks } from './live-person.ts'
import {
  agentOf,
  company,
  whomOf,
  good,
  joins,
  listIn,
  makePlace,
  openOffice,
  saying,
  type Caller,
  type Company,
  type Place,
} from './test-office.ts'

describe('live editing', () => {
  let place: Place, office: Office, acme: Company, ben: Caller, origin: string
  const clock = { ahead: 0 }
  beforeAll(async () => {
    place = await makePlace()
    office = openOffice(place, { now: () => new Date(Date.now() + clock.ahead) })
    origin = `http://127.0.0.1:${(await office.listen({ port: 0 })).port}`
    acme = await company(office, 'acme')
    ben = await joins(office, acme, 'ben', 'editor')
  }, 60_000)
  afterAll(async () => {
    await office.close()
    await place.drop()
  })
  const linesOf = async (id: string): Promise<readonly string[]> =>
    listIn(await acme.boss.read(id), 'text', Schema.Struct({ id: Schema.String })).map((l) => l.id)
  const both = async (title: string, lines: readonly (string | number)[]) => {
    const id = await acme.boss.note(title, lines, acme.shared),
      [a = '', b = ''] = await linesOf(id),
      one = goesLive(office, acme.boss, id, 1),
      two = goesLive(office, ben, id, 1)
    const [w1, w2] = [await one.next('welcome'), await two.next('welcome')]
    return { id, a, b, one, two, w1, w2 }
  }

  it('E02 shows each change to everybody in one order, and tells the author which one was theirs', async () => {
    const { id, a, b, one, two, w1 } = await both('Order', ['a', 'b'])
    expect(w1).toMatchObject({ revision: 1, role: 'owner', reload: false, missed: [], title: 'Order' })
    one.say(changing(7, 1, [puts(a, 'A')]))
    two.say(changing(9, 1, [puts(b, 'B')]))
    const heard = async (who: LivePerson) => [await who.next('changed'), await who.next('changed')] as const,
      [at1, at2] = [await heard(one), await heard(two)]
    expect(at1.map((m) => m.change.revision)).toEqual([2, 3])
    expect(at1.map((m) => m.change.id)).toEqual(at2.map((m) => m.change.id))
    expect(
      [...at1, ...at2]
        .filter((m) => m.yours !== undefined)
        .map((m) => m.yours ?? 0)
        .sort((x, y) => x - y),
    ).toEqual([7, 9])
    expect(await acme.boss.lines(id)).toEqual(['A', 'B'])
    const agent = await agentOf(ben)
    await agent.edit(id, [{ edit: 'deleteLine', at: 'L2' }])
    expect((await one.next('changed')).change).toMatchObject({ revision: 4, via: 'agent', byName: 'ben' })
  })
  it('E02 refuses a change to a place that somebody else has changed since, and saves nothing', async () => {
    const { id, a, one, two } = await both('Clash', ['a'])
    one.say(changing(1, 1, [puts(a, 'mine')]))
    await one.next('changed')
    two.say(changing(1, 1, [puts(a, 'other')]))
    expect(await two.next('refused')).toMatchObject({ turn: 1, refused: 'changed_since', message: saying('boss') })
    expect(await acme.boss.lines(id)).toEqual(['mine'])
  })
  it('E03 gives a person who comes back exactly what they missed, and saves a repeated change once', async () => {
    const { id, a, one, two } = await both('Away', ['a']),
      again = `g1-${randomUUID()}`
    two.say(changing(3, 1, [puts(a, 'typed')], again))
    await two.next('changed')
    two.leave()
    one.say(changing(1, 2, [puts(a, 'more')]))
    await one.next('changed')
    await one.next('changed')
    const back = goesLive(office, ben, id, 1),
      welcome = await back.next('welcome')
    expect([welcome.reload, welcome.missed?.map((c) => c.revision)]).toEqual([false, [2, 3]])
    back.say(changing(3, 1, [puts(a, 'typed')], again))
    expect(await back.next('changed')).toMatchObject({ yours: 3, change: { revision: 2 } })
    expect(await acme.boss.lines(id)).toEqual(['more'])
    back.say(changing(4, 3, [puts(a, 'else')], again))
    expect(await back.next('refused')).toMatchObject({ turn: 4, refused: 'invalid' })
    expect((await goesLive(office, ben, id, 99).next('welcome')).reload).toBe(true)
  })
  it('E01 takes a greeting that arrives twice as one', async () => {
    const { id } = await both('Twice', ['a']),
      heard: string[] = [],
      line = office.rooms.connect({
        send: (text) => {
          heard.push(text)
        },
        close: () => undefined,
      })
    const hello = JSON.stringify({ kind: 'hello', id, ticket: await office.rooms.tickets.keep(ben.key) })
    line.said(hello)
    line.said(hello)
    await line.settled()
    const kinds = heard.map(
      (text) => Schema.decodeUnknownSync(Schema.Struct({ kind: Schema.String }))(JSON.parse(text)).kind,
    )
    expect([kinds.filter((kind) => kind === 'welcome').length, kinds.includes('closed')]).toEqual([1, false])
    line.end()
  })
  it('E04 locks a place while somebody types there, for people and for agents, until they let go or have been away for 10 seconds', async () => {
    const { id, a, b, one, two, w1 } = await both('Locks', ['a', 'b'])
    one.say({ kind: 'hold', turn: 1_000_000_001, place: a })
    expect(await one.next('held')).toEqual({ kind: 'held', turn: 1_000_000_001 })
    expect(await two.next('holding')).toMatchObject({ place: a, by: { name: 'boss', connection: w1.connection } })
    two.say({ kind: 'hold', turn: 1_000_000_001, place: a })
    expect(await two.next('refused')).toMatchObject({
      turn: 1_000_000_001,
      refused: 'locked',
      message: saying('boss is typing'),
      by: w1.people.find((p) => p.name === 'boss')?.id,
    })
    two.say(changing(1, 1, [puts(a, 'over')]))
    expect(await two.next('refused')).toMatchObject({ turn: 1, refused: 'locked' })
    expect(
      await (await agentOf(ben)).tryEdit(id, [{ edit: 'setLine', at: 'L1', to: { text: 'agent' } }]),
    ).toMatchObject({ refused: 'locked' })
    two.say(changing(2, 1, [puts(b, 'free')]))
    expect(await two.next('changed')).toMatchObject({ yours: 2 })
    one.say({ kind: 'release', turn: 1_000_000_001 })
    const free = await two.next('holding')
    expect([free.place, free.by]).toEqual([a, undefined])
    two.say({ kind: 'hold', turn: 1_000_000_002, place: a })
    await two.next('held')
    two.leave()
    office.rooms.tick()
    one.say({ kind: 'hold', turn: 1_000_000_002, place: a })
    expect(await one.next('refused')).toMatchObject({ refused: 'locked' })
    clock.ahead += 11_000
    office.rooms.tick()
    one.say({ kind: 'hold', turn: 1_000_000_003, place: a })
    await one.next('held')
    one.leave()
    const back = goesLive(office, acme.boss, id, 2)
    await back.next('welcome')
    back.say({ kind: 'hold', turn: 1_000_000_003, place: a })
    expect((await back.next('held')).turn).toBe(1_000_000_003)
  })
  it('E05 shows who is here and where, also two tabs of one person', async () => {
    const { id, a, one, two } = await both('Here', ['a'])
    two.say({ kind: 'here', place: a })
    const seen = async (): Promise<number> => {
      const { people } = await one.next('people')
      return people.some((p) => p.place === a) ? people.length : seen()
    }
    expect(await seen()).toBe(2)
    const tab = goesLive(office, acme.boss, id, 1)
    expect((await tab.next('welcome')).people.map((p) => p.name).sort()).toEqual(['ben', 'boss', 'boss'])
    tab.leave()
  })
  it('P04 closes the connection at once when access ends, and not one later change arrives', async () => {
    const eve = await joins(office, acme, 'eve'),
      id = await acme.boss.note('Ends', ['a']),
      give = async (change: Readonly<Record<string, unknown>>) => {
        good(await acme.boss.approve(await acme.boss.send('share', { id, change, changeId: acme.boss.changeId() })))
      }
    await give({ kind: 'give', to: whomOf(acme, 'eve'), role: 'editor' })
    const [a = ''] = await linesOf(id),
      live = goesLive(office, eve, id, 1)
    await live.next('welcome')
    await give({ kind: 'give', to: whomOf(acme, 'eve'), role: 'viewer' })
    expect(await live.next('welcome')).toMatchObject({ role: 'viewer', reload: true })
    live.say(changing(1, 1, [puts(a, 'x')]))
    expect(await live.next('refused')).toMatchObject({ refused: 'not_allowed' })
    const ended = give({ kind: 'remove', from: whomOf(acme, 'eve') }).then(() =>
      acme.boss.edit(id, [{ edit: 'setLine', at: 'L1', to: { text: 'secret' } }]),
    )
    expect(await live.next('closed')).toEqual({ kind: 'closed', why: 'no_access' })
    await ended
    expect(JSON.stringify(live.heard)).not.toContain('secret')
    expect((await goesLive(office, eve, id, 1).next('closed')).why).toBe('no_access')
  })
  it('P06 never sends a viewer what only editors see', async () => {
    const id = await acme.boss.note('Viewer', ['slide'], acme.shared),
      vic = await joins(office, acme, 'vic', 'viewer'),
      live = goesLive(office, vic, id, 1)
    await live.next('welcome')
    await acme.boss.edit(id, [{ edit: 'setSecret', at: 'L1', text: 'do not say this' }])
    await acme.boss.edit(id, [{ edit: 'setLine', at: 'L1', to: { text: 'slide 2' } }])
    const late = goesLive(office, vic, id, 1)
    expect(await late.next('welcome')).toMatchObject({ reload: true })
    expect(JSON.stringify([...live.heard, ...late.heard])).not.toContain('do not say')
  })
  it('P06 lets a viewer who comes back read the file again, and gives missed changes only to an editor', async () => {
    const id = await acme.boss.note('Back', ['a'], acme.shared),
      bea = await joins(office, acme, 'bea', 'editor'),
      val = await joins(office, acme, 'val', 'viewer')
    await acme.boss.edit(id, [{ edit: 'setLine', at: 'L1', to: { text: 'b' } }])
    const welcomed = (who: Caller) => goesLive(office, who, id, 1).next('welcome')
    expect(await welcomed(bea)).toMatchObject({ role: 'editor', reload: false, missed: [{ says: 'setLine L1' }] })
    const forViewer = await welcomed(val)
    expect(forViewer).toMatchObject({ role: 'viewer', reload: true })
    expect(forViewer.missed).toBeUndefined()
  })
  it('E06 takes over the live line neither a false signature, nor an old changeId, nor a key that may only read', async () => {
    const { a, one, w1, w2 } = await both('False', ['a']),
      source = await acme.boss.note('Source', [1], acme.shared),
      mine = w1.people.find((p) => p.name === 'boss')?.id ?? '',
      his = w2.people.find((p) => p.name === 'ben')?.id ?? ''
    one.say(changing(1, 1, [remarks(a, 'signed by ben', his)]))
    expect(await one.next('refused')).toMatchObject({ turn: 1, refused: 'not_allowed' })
    one.say(changing(3, 1, [remarks(a, 'signed by me', mine)]))
    expect(await one.next('changed')).toMatchObject({ yours: 3 })
    one.say(changing(4, 2, [puts(a, 'x')], 'g0-old'))
    expect(await one.next('refused')).toMatchObject({ turn: 4, refused: 'went_back' })
    const reads = goesLive(office, await agentOf(acme.boss, true), source, 1)
    await reads.next('welcome')
    reads.say(changing(1, 1, [puts(a, 'x')]))
    expect(await reads.next('refused')).toMatchObject({ refused: 'not_allowed' })
  })
  it('L01 takes a linked number over the live line when it is what the other file says now and the person may open that file', async () => {
    const { boss } = acme,
      source = await boss.note('Model', [1], acme.shared),
      hidden = await boss.note('Secret', [1]),
      { id, a, b, one, two } = await both('Report', ['a', 'b'])
    for (const [turn, edit, reason] of [
      [1, links(a, source, { number: 7 }), 'unsupported'],
      [2, links(a, source, { total: 5, number: 5 }), 'changed_since'],
      [3, links(a, 'a_nothere'), 'not_allowed'],
    ] as const) {
      one.say(changing(turn, 1, [edit]))
      expect(await one.next('refused')).toMatchObject({ turn, refused: reason })
    }
    two.say(changing(1, 1, [links(b, hidden)]))
    const shut = await two.next('refused')
    expect([shut.turn, shut.refused, shut.message.includes('Secret')]).toEqual([1, 'not_allowed', false])
    one.say(changing(4, 1, [links(a, hidden)]))
    expect(await one.next('refused')).toMatchObject({ turn: 4, refused: 'not_allowed', message: saying('ben') })
    expect(await boss.lines(id)).toEqual(['a', 'b'])
    two.say(changing(2, 1, [links(a, source)]))
    expect(await two.next('changed')).toMatchObject({ yours: 2, change: { revision: 2 } })
    await boss.edit(source, [{ edit: 'setLine', at: 'L1', to: { number: 9 } }])
    one.say(changing(5, 2, [links(b, source)]))
    const heard = [await one.next('changed'), await one.next('changed')]
    expect(heard[1]).toMatchObject({ yours: 5, change: { revision: 3 } })
    expect(await boss.lines(id)).toEqual(['1', '1'])
  })
  it('E05 closes the line of a deleted file, and works over a real connection with a ticket that works once', async () => {
    const id = await acme.boss.note('Wire', ['a'], acme.shared),
      [a = ''] = await linesOf(id)
    const ticket = async (): Promise<string> =>
      Schema.decodeUnknownSync(Schema.Struct({ ticket: Schema.String }))(
        await (
          await fetch(`${origin}/v1/ticket`, {
            method: 'POST',
            headers: { ...acme.boss.shows, 'content-type': 'application/json' },
            body: '{}',
          })
        ).json(),
      ).ticket
    const dial = (): LivePerson => new LivePerson((hear) => overTheWire(`${origin.replace('http', 'ws')}/live`, hear))
    const once = await ticket(),
      first = dial(),
      second = dial()
    first.say({ kind: 'hello', id, revision: 1, ticket: once })
    expect(await first.next('welcome')).toMatchObject({ revision: 1 })
    second.say({ kind: 'hello', id, revision: 1, ticket: once })
    expect(await second.next('closed')).toMatchObject({ why: 'no_access' })
    first.say(changing(1, 1, [puts(a, 'over the wire')]))
    expect(await first.next('changed')).toMatchObject({ yours: 1 })
    good(await acme.boss.approve(await acme.boss.send('delete', { id, changeId: acme.boss.changeId() })))
    expect(await first.next('closed')).toMatchObject({ why: 'deleted' })
  })
})
