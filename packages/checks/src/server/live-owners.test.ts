import { randomUUID } from 'node:crypto'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { Schema } from 'effect'
import type { Office } from '@office/server'
import { changing, goesLive, puts, type LivePerson } from './live-person.ts'
import {
  company,
  idIn,
  joins,
  listIn,
  makePlace,
  openOffice,
  type Caller,
  type Company,
  type Place,
} from './test-office.ts'

const withoutAClock = 600_000

describe('whose change and whose file it is', () => {
  let place: Place, office: Office, acme: Company, ben: Caller
  const clock = { ahead: 0 }
  beforeAll(async () => {
    place = await makePlace()
    office = openOffice(place, { now: () => new Date(Date.now() + clock.ahead) })
    acme = await company(office, 'acme')
    ben = await joins(office, acme, 'ben', 'editor')
  }, 60_000)
  afterAll(async () => {
    await office.close()
    await place.drop()
  })
  const linesOf = async (id: string, more: Readonly<Record<string, unknown>> = {}): Promise<readonly string[]> =>
    listIn(await acme.boss.read(id, more), 'text', Schema.Struct({ id: Schema.String })).map((l) => l.id)
  const begins = async (title: string, lines: readonly string[]) => {
    const id = await acme.boss.note(title, lines, acme.shared),
      [a = '', b = ''] = await linesOf(id)
    return { id, a, b }
  }
  const live = async (
    who: Caller,
    id: string,
    revision = 1,
    more: { readonly draft?: string; readonly was?: string; readonly on?: Office } = {},
  ) => {
    const person = goesLive(more.on ?? office, who, id, revision, more.draft, more.was)
    return { person, welcome: await person.next('welcome') }
  }
  const answered = (person: LivePerson, turn: number) =>
    person.untilHeard((heard) =>
      heard.find((m) => (m.kind === 'changed' && m.yours === turn) || (m.kind === 'refused' && m.turn === turn)),
    )

  it('E01 never takes the change of somebody else for an own one, also when both have the same changeId', async () => {
    const { id, a, b } = await begins('Same IDs', ['a', 'b']),
      one = await live(acme.boss, id),
      two = await live(ben, id),
      changeId = `g1-${randomUUID()}`
    one.person.say(changing(7, 1, [puts(a, 'A')], changeId))
    two.person.say(changing(9, 1, [puts(b, 'B')], changeId))
    expect([await answered(one.person, 7), await answered(two.person, 9)]).toMatchObject([
      { kind: 'changed', change: { byName: 'boss', changeId } },
      { kind: 'changed', change: { byName: 'ben', changeId } },
    ])
    for (const [{ person }, name] of [
      [one, 'boss'],
      [two, 'ben'],
    ] as const) {
      const heard = await person.untilHeard((said) => {
        const all = said.flatMap((m) => (m.kind === 'changed' ? [m] : []))
        return all.length < 2 ? undefined : all
      })
      expect(
        heard.filter((m) => m.yours !== undefined || m.change.changeId === changeId).map((m) => m.change.byName),
      ).toEqual([name])
    }
    const back = await live(ben, id)
    expect(back.welcome.missed?.filter((c) => c.changeId === changeId).map((c) => c.byName)).toEqual(['ben'])
    expect(await acme.boss.lines(id)).toEqual(['A', 'B'])
  })
  it('E03 lets one of two tabs of a person write over the other only after it has seen it', async () => {
    const { id, a } = await begins('Two tabs', ['a']),
      one = await live(acme.boss, id),
      two = await live(acme.boss, id)
    one.person.say(changing(1, 1, [puts(a, 'first tab')]))
    await answered(one.person, 1)
    two.person.say(changing(1, 1, [puts(a, 'second tab')]))
    expect(await answered(two.person, 1)).toMatchObject({ kind: 'refused', refused: 'changed_since' })
    one.person.say(changing(2, 1, [puts(a, 'first tab goes on')]))
    expect(await answered(one.person, 2)).toMatchObject({ kind: 'changed' })
    expect(await acme.boss.lines(id)).toEqual(['first tab goes on'])
  })
  it('E05 lets a tab go on typing where it was after its line was cut', async () => {
    const { id, a } = await begins('Cut line', ['a']),
      one = await live(acme.boss, id),
      other = await live(acme.boss, id)
    one.person.say(changing(1, 1, [puts(a, 'typed')]))
    await answered(one.person, 1)
    one.person.leave()
    const back = await live(acme.boss, id, 1, { was: one.welcome.connection })
    back.person.say(changing(2, 1, [puts(a, 'typed on')]))
    expect(await answered(back.person, 2)).toMatchObject({ kind: 'changed' })
    const his = await live(ben, id, 1, { was: back.welcome.connection })
    his.person.say(changing(1, 1, [puts(a, 'not his')]))
    expect(await answered(his.person, 1)).toMatchObject({ kind: 'refused', refused: 'changed_since' })
    other.person.say(changing(1, 1, [puts(a, 'the other tab')]))
    expect(await answered(other.person, 1)).toMatchObject({ kind: 'refused', refused: 'changed_since' })
  })
  it('E04 gives no lock and saves no draft on a server that has lost the file to another one', async () => {
    const { id, a } = await begins('Moved draft', ['a']),
      draft = idIn(
        await acme.boss.edit(id, [{ edit: 'insertLine', after: 'L1', line: { text: 'b' } }], { draft: 'new' }),
        'draft',
      ),
      slow = await live(acme.boss, id, 1, { draft })
    await place.database.ask("update artifact set server_until = now() - interval '1 second' where id = $1", [id])
    const second = openOffice(place)
    try {
      const fast = await live(acme.boss.on(second), id, 1, { draft, on: second })
      fast.person.say({ kind: 'hold', turn: 1, place: a })
      await fast.person.next('held')
      slow.person.say(changing(1, 1, [puts(a, 'over the lock')]))
      expect(await answered(slow.person, 1)).toMatchObject({ kind: 'refused', refused: 'moved' })
      slow.person.say({ kind: 'hold', turn: 2, place: a })
      expect(await answered(slow.person, 2)).toMatchObject({ kind: 'refused', refused: 'moved' })
      fast.person.say(changing(3, 1, [puts(a, 'under the lock')]))
      expect(await answered(fast.person, 3)).toMatchObject({ kind: 'changed' })
      expect(await acme.boss.on(second).lines(id, { draft })).toEqual(['under the lock', 'b'])
    } finally {
      await second.close()
    }
  })
  it('E04 saves a draft without a live line on either server, and both read the same', async () => {
    const { id } = await begins('Draft takes it', ['a']),
      draft = idIn(
        await acme.boss.edit(id, [{ edit: 'insertLine', after: 'L1', line: { text: 'b' } }], { draft: 'new' }),
        'draft',
      ),
      second = openOffice(place)
    try {
      await acme.boss.on(second).edit(id, [{ edit: 'setLine', at: 'L1', to: { text: 'x' } }], { draft })
      expect(await acme.boss.lines(id, { draft })).toEqual(['x', 'b'])
      await place.database.ask("update artifact set server_until = now() - interval '1 second' where id = $1", [id])
      await acme.boss
        .on(second)
        .edit(id, [{ edit: 'setLine', at: 'L1', to: { text: 'y' } }], { draft, baseRevision: 2 })
      await acme.boss.edit(id, [{ edit: 'setLine', at: 'L2', to: { text: 'z' } }], { draft })
      for (const its of [office, second]) expect(await acme.boss.on(its).lines(id, { draft })).toEqual(['y', 'z'])
    } finally {
      await second.close()
    }
  })
  it('E04 answers a person whose line opened in the moment in which the server started', async () => {
    for (const n of [1, 2, 3]) {
      const { id, a } = await begins(`Just started ${n}`, ['a'])
      await place.database.ask('update artifact set server_until = null where id = $1', [id])
      const started = openOffice(place)
      try {
        const { person } = await live(ben.on(started), id, 1, { on: started })
        person.say(changing(1, 1, [puts(a, 'typed')]))
        expect(await answered(person, 1)).toMatchObject({ kind: 'changed', change: { revision: 2 } })
      } finally {
        await started.close()
      }
    }
  })
  it(
    'E05 tells a page that was away for long to load again, without reading all that it missed, and has lost and doubled nothing when another server owns the file',
    async () => {
      const { id, a } = await begins('Long past', ['a']),
        agent = await live(ben, id),
        sent = Array.from({ length: 520 }, (_, n) => `g1-${randomUUID()}-${n + 1}`)
      const saved = async (): Promise<unknown> =>
          place.database.ask(
            'select revision::int, change_id as "changeId" from change where artifact_id = $1 and revision > 1 order by revision',
            [id],
          ),
        all = sent.map((changeId, n) => ({ revision: n + 2, changeId }))
      for (const [at, changeId] of sent.entries()) {
        const n = at + 1
        agent.person.say(changing(n, n, [puts(a, `${n}`)], changeId))
        if (n % 40 === 0) await answered(agent.person, n)
      }
      expect(agent.person.heard.flatMap((m) => (m.kind === 'changed' ? [m.yours] : []))).toEqual(
        sent.map((_, at) => at + 1),
      )
      agent.person.leave()
      expect(await saved()).toEqual(all)
      await office.care.run()
      await place.database.ask("update change set recorded = '\\x00' where artifact_id = $1 and revision < 10", [id])
      await place.database.ask('update artifact set server_until = null where id = $1', [id])
      const later = openOffice(place)
      try {
        expect((await live(ben.on(later), id, 1, { on: later })).welcome).toMatchObject({ revision: 521, reload: true })
        const back = await live(ben.on(later), id, 500, { on: later, was: agent.welcome.connection })
        expect(back.welcome.missed?.map((c) => c.changeId)).toEqual(sent.slice(499))
        back.person.say(changing(520, 520, [puts(a, '520')], sent[519]))
        back.person.say(changing(521, 521, [puts(a, '521')], 'g1-after-the-owner-changed'))
        expect(await answered(back.person, 521)).toMatchObject({ kind: 'changed', change: { revision: 522 } })
        expect(await saved()).toEqual([...all, { revision: 522, changeId: 'g1-after-the-owner-changed' }])
        expect(await acme.boss.on(later).lines(id)).toEqual(['521'])
      } finally {
        await later.close()
      }
    },
    withoutAClock,
  )
  it('R07 writes down no request while a live line rests, and one when a new day changes the file', async () => {
    const its = await company(office, 'rests'),
      id = await its.boss.note('At rest', ['a'], its.shared),
      count = async (): Promise<unknown> =>
        place.database.ask('select count(*)::int as n from request where organisation_id = $1', [its.id])
    const { person } = await live(its.boss, id),
      before = await count()
    for (let n = 0; n < 3; n++) await office.rooms.checkAll()
    expect(await count()).toEqual(before)
    clock.ahead += 86_400_000
    await office.rooms.checkAll()
    expect((await person.next('changed')).change).toMatchObject({ via: 'system', revision: 2 })
    const after = await count()
    expect(after).not.toEqual(before)
    await office.rooms.checkAll()
    expect(await count()).toEqual(after)
  })
})
