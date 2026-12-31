import type { Office, Reply } from '@office/server'
import { isRefusal, type Refusal } from '@office/core'
import { afterAll, beforeAll, describe, expect, it, vi } from 'vitest'
import { Schema } from 'effect'
import { changing, goesLive, puts, type LivePerson } from './live-person.ts'
import {
  company,
  good,
  idIn,
  listIn,
  makePlace,
  numberIn,
  openOffice,
  saying,
  type Caller,
  type Company,
  type Place,
} from './test-office.ts'

interface At {
  readonly id: string
  readonly line: string
  readonly server: Office
  readonly person: LivePerson
  readonly revision: number
}
describe('files that are open on several servers', () => {
  let place: Place, here: Office, others: readonly Office[], acme: Company
  beforeAll(async () => {
    place = await makePlace()
    here = openOffice(place, { server: 'here' })
    others = ['first', 'second', 'third'].map((server) => openOffice(place, { server }))
    acme = await company(here, 'acme')
    await Promise.all([here, ...others].map((office) => office.listen({ port: 0 })))
  }, 60_000)
  afterAll(async () => {
    await Promise.all([here, ...others].map((office) => office.close()))
    await place.drop()
  })
  const opens = async (server: Office, title: string): Promise<At> => {
    const id = await acme.boss.on(server).note(title, ['before', 'other'], acme.shared),
      [line] = listIn(await acme.boss.on(server).read(id), 'text', Schema.Struct({ id: Schema.String }))
    const person = goesLive(server, acme.boss, id),
      { revision } = await person.next('welcome')
    return { id, line: line?.id ?? '', server, person, revision }
  }
  const edits = async (who: Caller, id: string, text: string, request?: string): Promise<Reply | Refusal> => {
    const basis = await who.do('fetch', { id, what: 'outline', ...(request === undefined ? {} : { request }) })
    return who.send('edit', {
      id,
      request: idIn(basis, 'request'),
      seen: [idIn(basis, 'seen')],
      baseRevision: numberIn(basis),
      edits: [{ edit: 'setLine', at: 'L1', to: { text } }],
      changeId: who.changeId(),
    })
  }
  const inAll = async (files: readonly At[]): Promise<string> => {
    let request: string | undefined
    for (const { id, server } of files)
      request = idIn(good(await edits(acme.boss.on(server), id, 'after', request)), 'request')
    return request ?? ''
  }
  const firstLines = (files: readonly At[]) => Promise.all(files.map(async ({ id }) => (await acme.boss.lines(id))[0]))
  const hears = ({ person }: At, revision: number) =>
    vi.waitFor(
      () => {
        const changes = person.heard.flatMap((m) =>
          m.kind === 'changed' ? [m.change] : m.kind === 'welcome' ? (m.missed ?? []) : [],
        )
        expect(changes.map((c) => Number(c.revision)).filter((r) => r === revision)).toHaveLength(1)
      },
      { timeout: 5_000, interval: 20 },
    )

  it('E20 takes back a request in files that people have open on other servers, and shows it to them at once', async () => {
    const files = await Promise.all(others.map((server, i) => opens(server, `Open ${i}`))),
      request = await inAll(files)
    expect(await firstLines(files)).toEqual(['after', 'after', 'after'])
    good(await acme.boss.send('undo', { of: [request], changeId: acme.boss.changeId() }))
    expect(await firstLines(files)).toEqual(['before', 'before', 'before'])
    for (const file of files) {
      await hears(file, file.revision + 2)
      file.person.say(changing(1, file.revision + 2, [puts(file.line, 'typed on')]))
      await hears(file, file.revision + 3)
    }
    expect(await firstLines(files)).toEqual(['typed on', 'typed on', 'typed on'])
  }, 60_000)
  it('E20 takes nothing back while somebody types there on another server, and does once they have stopped', async () => {
    const files = await Promise.all(others.map((server, i) => opens(server, `Typing ${i}`))),
      request = await inAll(files),
      typing = files[1],
      undoes = () => acme.boss.send('undo', { of: [request], changeId: acme.boss.changeId() })
    typing?.person.say({ kind: 'hold', turn: 1, place: typing.line })
    await typing?.person.next('held')
    expect(await undoes()).toMatchObject({ refused: 'locked', message: saying('boss is typing') })
    expect(await firstLines(files)).toEqual(['after', 'after', 'after'])
    typing?.person.say({ kind: 'release', turn: 1 })
    await vi.waitFor(
      async () => {
        good(await undoes())
      },
      { timeout: 5_000, interval: 50 },
    )
    expect(await firstLines(files)).toEqual(['before', 'before', 'before'])
  }, 60_000)
  it('E20 ends two undos that meet, and edits of live people meanwhile, without one waiting for ever', async () => {
    const files = await Promise.all([...others, here].map((server, i) => opens(server, `Meets ${i}`))),
      all = [here, ...others]
    const requests = [await inAll(files), await inAll([...files].reverse())]
    const both = await Promise.all([
      ...requests.map((request, i) =>
        acme.boss.on(all[i + 1] ?? here).send('undo', { of: [request], changeId: acme.boss.changeId() }),
      ),
      ...files.map(async ({ person, revision, line }) => {
        person.say(changing(9, revision, [puts(line, 'meanwhile')]))
        await vi.waitFor(
          () => {
            expect(person.heard.some((m) => m.kind === 'changed' || m.kind === 'refused')).toBe(true)
          },
          { timeout: 10_000 },
        )
      }),
    ])
    expect(both).toHaveLength(6)
    for (const file of files) {
      const revisions = (
        await place.database.ask(
          "select revision::int as r from change where artifact_id = $1 and branch = 'main' order by revision",
          [file.id],
        )
      ).map((r) => Number(r['r']))
      expect(revisions).toEqual(revisions.map((_, i) => i + 1))
    }
  }, 60_000)
  it('E20 keeps the request closed when the server stops right after closing it, and goes on when undo is pressed again', async () => {
    const files = await Promise.all(others.slice(0, 2).map((server, i) => opens(server, `Stops ${i}`))),
      request = await inAll(files),
      late = await acme.boss.note('Late', ['before'], acme.shared),
      [first] = files
    first?.person.say({ kind: 'hold', turn: 1, place: first.line })
    await first?.person.next('held')
    expect(isRefusal(await acme.boss.send('undo', { of: [request], changeId: acme.boss.changeId() }))).toBe(true)
    expect(await edits(acme.boss.on(here), late, 'after', request)).toMatchObject({ refused: 'request_closed' })
    first?.person.say({ kind: 'release', turn: 1 })
    await vi.waitFor(
      async () => {
        good(await acme.boss.send('undo', { of: [request], request, changeId: acme.boss.changeId() }))
      },
      { timeout: 5_000, interval: 50 },
    )
    expect([...(await firstLines(files)), ...(await acme.boss.lines(late))]).toEqual(['before', 'before', 'before'])
  }, 60_000)
})
