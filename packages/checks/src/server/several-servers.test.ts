import { fork, type ChildProcess } from 'node:child_process'
import { once } from 'node:events'
import { fileURLToPath } from 'node:url'
import { afterAll, beforeAll, describe, expect, it, vi } from 'vitest'
import { type FromServer } from '@office/core'
import { Schema } from 'effect'
import type { Office } from '@office/server'
import { Browser } from './browser.ts'
import { changing, LivePerson, overTheWire, puts } from './live-person.ts'
import { overHttp } from './over-http.ts'
import { company, listIn, makePlace, openOffice, type Caller, type Company, type Place } from './test-office.ts'

interface Server {
  readonly origin: string
  readonly process: ChildProcess
}
const numbers = (n: number): readonly number[] => Array.from({ length: n }, (_, i) => i)
const answer = (person: LivePerson, from: number, kinds: readonly FromServer['kind'][]): Promise<FromServer> =>
  vi.waitFor(
    () => {
      const found = person.heard.slice(from).find((m) => kinds.includes(m.kind))
      if (found === undefined) throw new Error(`Nothing like ${kinds.join(' or ')} was heard`)
      return found
    },
    { timeout: 5_000, interval: 5 },
  )
describe('several servers on one database', () => {
  let place: Place, office: Office, acme: Company
  const lease = 10,
    started: ChildProcess[] = []
  const starts = async (server: string): Promise<Server> => {
    const child = fork(fileURLToPath(new URL('./one-server.ts', import.meta.url)), {
      execArgv: ['--disable-warning=ExperimentalWarning'],
    })
    started.push(child)
    child.send({
      owner: place.database.owner,
      password: place.database.password,
      files: place.folder,
      server,
      leaseSeconds: lease,
    })
    const [port] = Schema.decodeUnknownSync(Schema.Array(Schema.Finite))((await once(child, 'message')).slice(0, 1))
    return { origin: `http://127.0.0.1:${port}`, process: child }
  }
  beforeAll(async () => {
    place = await makePlace()
    office = openOffice(place, { leaseSeconds: lease })
    acme = await company(office, 'acme')
  }, 60_000)
  afterAll(async () => {
    for (const child of started) child.kill('SIGKILL')
    await office.close()
    await place.drop()
  })
  const dials = async (
    { origin }: Server,
    who: Caller,
    id: string,
    revision: number,
  ): Promise<{ readonly person: LivePerson; readonly revision: number } | undefined> => {
    const { json } = await new Browser(origin).post('/v1/ticket', {}, who.shows),
      { ticket } = Schema.decodeUnknownSync(Schema.Struct({ ticket: Schema.String }))(json)
    const person = new LivePerson((hear) => overTheWire(`${origin.replace('http', 'ws')}/live`, hear))
    person.say({ kind: 'hello', id, ticket, revision })
    const first = await answer(person, 0, ['welcome', 'closed'])
    return first.kind === 'welcome' ? { person, revision: first.revision } : undefined
  }
  const begins = async (title: string): Promise<{ readonly id: string; readonly line: string }> => {
    const id = await acme.boss.note(title, ['a'], acme.shared),
      [line] = listIn(await acme.boss.read(id), 'text', Schema.Struct({ id: Schema.String }))
    await place.database.ask('update artifact set server_until = null where id = $1', [id])
    return { id, line: line?.id ?? '' }
  }
  const getsIn = (server: Server, id: string, revision: number) =>
    vi.waitFor(
      async () => {
        const inside = await dials(server, acme.boss, id, revision)
        if (inside === undefined) throw new Error('Another server still has this file')
        return inside
      },
      { timeout: 60_000, interval: 50 },
    )
  const moves = async (
    { id, line }: Awaited<ReturnType<typeof begins>>,
    from: Server,
    to: Server,
    stop: () => Promise<void>,
  ): Promise<{ readonly waited: number; readonly lines: readonly string[]; readonly revisions: readonly number[] }> => {
    let { person, revision } = await getsIn(from, id, 0)
    const typed = async (text: string, changeId: string): Promise<boolean> => {
      const { length } = person.heard
      person.say(changing(1, revision, [puts(line, text)], changeId))
      const its = await answer(person, length, ['changed', 'refused'])
      if (its.kind !== 'changed') return false
      revision = its.change.revision
      return true
    }
    for (const n of numbers(10)) expect(await typed(`${n}`, acme.boss.changeId())).toBe(true)
    const last = acme.boss.changeId()
    person.say(changing(2, revision, [puts(line, 'the last one')], last))
    await stop()
    const began = performance.now()
    expect(await overHttp(acme.boss, to.origin).caller.lines(id)).toHaveLength(1)
    ;({ person, revision } = await getsIn(to, id, revision))
    const waited = performance.now() - began
    expect(await typed('the last one', last)).toBe(true)
    const revisions = (
      await place.database.ask(
        "select revision::int as r from change where artifact_id = $1 and branch = 'main' order by revision",
        [id],
      )
    ).map((r) => Number(r['r']))
    person.leave()
    return { waited, lines: await overHttp(acme.boss, to.origin).caller.lines(id), revisions }
  }

  it('E13 hands every file over at once when a server is stopped, also in the middle of typing', async () => {
    const [one, two] = await Promise.all([starts('one'), starts('two')]),
      file = await begins('Stopped')
    const { waited, lines, revisions } = await moves(file, one, two, async () => {
      one.process.send('stop')
      await once(one.process, 'exit')
    })
    expect([lines, revisions]).toEqual([['the last one'], numbers(12).map((n) => n + 1)])
    expect(waited).toBeLessThan(lease * 500)
  }, 300_000)
  it('E13 opens a file on another server within the lease when its server is killed', async () => {
    const [one, two] = await Promise.all([starts('three'), starts('four')]),
      file = await begins('Killed')
    const { waited, lines, revisions } = await moves(file, one, two, async () => {
      one.process.kill('SIGKILL')
      await once(one.process, 'exit')
    })
    expect([lines, revisions]).toEqual([['the last one'], numbers(12).map((n) => n + 1)])
    expect(waited).toBeLessThan((lease + 2) * 1_000)
  }, 300_000)
  it('E13 refuses a server that wakes up in a file that another one has taken, before that one has saved anything', async () => {
    const [one, two] = await Promise.all([starts('seven'), starts('eight')]),
      { id, line } = await begins('Woken early')
    const sleeper = await getsIn(one, id, 0)
    one.process.kill('SIGSTOP')
    const awake = await getsIn(two, id, 0),
      { length } = sleeper.person.heard
    expect(
      await place.database.ask('select server, revision::int as revision from artifact where id = $1', [id]),
    ).toEqual([{ server: 'eight', revision: 1 }])
    one.process.kill('SIGCONT')
    sleeper.person.say(changing(1, sleeper.revision, [puts(line, 'from one')]))
    await answer(sleeper.person, length, ['refused', 'closed'])
    expect(await acme.boss.lines(id)).toEqual(['a'])
    awake.person.say(changing(1, awake.revision, [puts(line, 'from two')]))
    await answer(awake.person, 0, ['changed'])
    expect(await acme.boss.lines(id)).toEqual(['from two'])
  }, 300_000)
  it('E13 lets a server that was asleep for too long save nothing in a file that another one has taken', async () => {
    const [one, two] = await Promise.all([starts('five'), starts('six')]),
      { id, line } = await begins('Asleep')
    const sleeper = await getsIn(one, id, 0)
    one.process.kill('SIGSTOP')
    const awake = await getsIn(two, id, 0),
      { length } = sleeper.person.heard
    awake.person.say(changing(1, awake.revision, [puts(line, 'from two')]))
    await answer(awake.person, 0, ['changed'])
    one.process.kill('SIGCONT')
    sleeper.person.say(changing(1, sleeper.revision, [puts(line, 'from one')]))
    await answer(sleeper.person, length, ['refused', 'closed'])
    expect(await acme.boss.lines(id)).toEqual(['from two'])
    expect(
      await overHttp(acme.boss, one.origin).caller.tryEdit(id, [{ edit: 'setLine', at: 'L1', to: { text: 'late' } }]),
    ).toMatchObject({ status: 'done', revision: 3 })
    expect(await acme.boss.lines(id)).toEqual(['late'])
  }, 300_000)
})
