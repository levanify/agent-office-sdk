import type { ArtifactType, FileKind, RawEdit } from '@office/core'
import type { HasMargin } from '@office/draw'
import { Lifetime } from '@office/draw/editor'
import { joinedTypes, type Office } from '@office/server'
import { Effect, Schema } from 'effect'
import { madeFirst } from '@office/core'
import { Calls } from '../../../react/src/connection/calls.ts'
import { FileConnection } from '../../../react/src/connection/file-connection.ts'
import { Wire } from '../../../react/src/connection/wire.ts'
import type { Turns } from '../long-runs/turns.ts'
import { FaultyDoor, noFaults, pause, type Faults, type Planned } from './faulty-door.ts'
import { company, idIn, joins, makePlace, openOffice, type Caller, type Company, type Place } from './test-office.ts'
import { promised } from '../../../react/src/connection/page-runner.ts'

export interface Played<Reader extends HasMargin, Writer extends Reader> {
  readonly kind: FileKind
  readonly type: ArtifactType<string, Reader, Writer>
  readonly file: { readonly name: string; readonly bytes: Uint8Array }
  readonly next: (turns: Turns, reader: Reader) => RawEdit
  readonly says: (reader: Reader) => string
  readonly faults: (snapshot: Uint8Array) => readonly string[]
}
export interface Tab<Reader extends HasMargin, Writer extends Reader> {
  readonly name: string
  readonly door: FaultyDoor
  readonly life: Lifetime
  readonly open: FileConnection<Reader, Writer>
  readonly calls: Calls
}
const longestWait = 240_000,
  names = ['ann', 'ben', 'cas', 'dan'] as const
const Saved = Schema.Struct({
  change_id: Schema.String,
  connection: Schema.NullOr(Schema.String),
  revision: madeFirst(Number, Schema.Finite),
})
const Ticket = Schema.Struct({ ticket: Schema.String })
const nothing = (): void => undefined,
  Signed = Schema.Struct({ person: Schema.Struct({ id: Schema.String, name: Schema.String }) })

export class Servers {
  readonly place: Place
  readonly offices: readonly [Office, Office]
  readonly people: readonly Caller[]
  readonly company: Company
  readonly #reported: readonly string[]
  private constructor(
    place: Place,
    offices: readonly [Office, Office],
    acme: Company,
    people: readonly Caller[],
    reported: readonly string[],
  ) {
    this.place = place
    this.offices = offices
    this.company = acme
    this.people = people
    this.#reported = reported
  }
  get reported(): readonly string[] {
    return this.#reported
  }
  static async start(): Promise<Servers> {
    const place = await makePlace(),
      types = await joinedTypes(new URL('../../../draw/fonts/', import.meta.url)),
      reported: string[] = []
    const opens = (server: string): Office =>
        openOffice(place, {
          types,
          server,
          report: (error) => {
            reported.push(error instanceof Error ? (error.stack ?? error.message) : JSON.stringify(error))
          },
        }),
      offices = [opens('one'), opens('two')] as const,
      acme = await company(offices[0], 'acme'),
      people: Caller[] = [acme.boss]
    for (const name of names) people.push(await joins(offices[0], acme, name, 'editor'))
    return new Servers(place, offices, acme, people, reported)
  }
  async close(): Promise<void> {
    for (const office of this.offices) await office.close()
    await this.place.drop()
  }
}
async function begins(servers: Servers, { kind, file }: Pick<Played<never, never>, 'kind' | 'file'>): Promise<string> {
  const { boss, shared } = servers.company,
    sent = await boss.do('upload', { name: file.name, size: file.bytes.length }),
    url = new URL(idIn(sent, 'url'))
  await servers.offices[0].http.fetch(
    new Request(url, {
      method: 'PUT',
      body: new Uint8Array(file.bytes),
      headers: { 'content-type': 'application/octet-stream' },
    }),
    {},
  )
  return idIn(await boss.do('create', { type: kind, title: 'Live', from: idIn(sent, 'uploadId'), in: shared }))
}

export interface Found {
  readonly wrong: string | undefined
  readonly counts: { readonly lost: number; readonly saved: number }
}
export interface LiveSettings {
  readonly seed: number
  readonly people?: number
  readonly planned?: (person: number) => Planned
}
class Outside {
  #owner: 0 | 1 = 0
  #faults: Faults = noFaults
  get owner(): 0 | 1 {
    return this.#owner
  }
  get faults(): Faults {
    return this.#faults
  }
  changesHands(): void {
    this.#owner = this.#owner === 0 ? 1 : 0
  }
  readonly becomes = (faults: Faults): void => {
    this.#faults = faults
  }
}
export class LiveFile<Reader extends HasMargin, Writer extends Reader> {
  readonly id: string
  readonly tabs: readonly Tab<Reader, Writer>[]
  readonly outside: Outside
  readonly #servers: Servers
  readonly #played: Played<Reader, Writer>
  readonly #before: number
  private constructor(
    servers: Servers,
    played: Played<Reader, Writer>,
    id: string,
    tabs: readonly Tab<Reader, Writer>[],
    outside: Outside,
  ) {
    this.#servers = servers
    this.#played = played
    this.id = id
    this.tabs = tabs
    this.outside = outside
    this.#before = servers.reported.length
  }
  static readonly open = async <Reader extends HasMargin, Writer extends Reader>(
    servers: Servers,
    played: Played<Reader, Writer>,
    { seed, people = servers.people.length, planned }: LiveSettings,
  ): Promise<LiveFile<Reader, Writer>> => {
    const id = await begins(servers, played),
      outside = new Outside(),
      tabs: Tab<Reader, Writer>[] = []
    for (const [i, person] of servers.people.slice(0, people).entries()) {
      const door = new FaultyDoor(
          person.key,
          seed * 31 + i,
          () => servers.offices[outside.owner],
          () => outside.faults,
          planned?.(i),
        ),
        life = new Lifetime(),
        calls = new Calls(door, life, nothing),
        name = names[i - 1] ?? 'boss'
      const wire = new Wire(
        door,
        calls,
        Effect.map(
          calls.send({ method: 'POST', path: '/v1/ticket', body: '{}' }),
          (answer) => Schema.decodeUnknownSync(Ticket)(JSON.parse(answer.text())).ticket,
        ),
      )
      const {
        person: { id: who, name: called },
      } = Schema.decodeUnknownSync(Signed)(
        JSON.parse((await promised(calls.send({ method: 'GET', path: '/v1/me' }))).text()),
      )
      tabs.push({
        name,
        door,
        life,
        calls,
        open: new FileConnection<Reader, Writer>({
          type: played.type,
          wire,
          id,
          kind: played.kind,
          snapshot: await promised(wire.snapshot(id)),
          me: { id: who, name: called, colour: '#1f5eff', connection: name },
          serverDoes: undefined,
          toReview: nothing,
          toApprove: nothing,
          openFile: nothing,
          othersChanged: nothing,
          placed: nothing,
          titled: nothing,
          mayLess: nothing,
          endedFor: nothing,
          onlyReads: () => false,
          stopped: nothing,
          kept: [],
        }),
      })
    }
    return new LiveFile(servers, played, id, tabs, outside)
  }
  get where(): Office {
    return this.#servers.offices[this.outside.owner]
  }
  close(): void {
    for (const { open, life } of this.tabs) {
      open.close()
      life.close()
    }
  }
  async moves(): Promise<void> {
    await this.#servers.place.database.ask(
      "update artifact set server_until = now() - interval '1 second' where id = $1",
      [this.id],
    )
    this.outside.changesHands()
    for (const { door } of this.tabs) door.cut()
  }
  #restless(): readonly string[] {
    return this.tabs.flatMap(({ name, open }) => {
      const { line, waiting, unfinished, toAsk, ended } = open.view()
      return line === 'connected' && waiting === 0 && unfinished === toAsk.length && ended === undefined
        ? []
        : [`${name}: ${line}, ${waiting} waiting, ${unfinished} unfinished, ${ended ?? 'open'}`]
    })
  }
  async settles(): Promise<{ readonly revision: number; readonly wrong: string | undefined }> {
    for (const from = Date.now(); ;) {
      const [head] = await this.#servers.place.database.ask('select revision from artifact where id = $1', [this.id]),
        revision = Number(head?.['revision']),
        late = this.#restless()
      if (late.length === 0 && this.tabs.every(({ open }) => open.view().revision === revision))
        return { revision, wrong: undefined }
      if (Date.now() - from > longestWait)
        return {
          revision,
          wrong: `After ${longestWait / 1_000} s without faults the server is at ${revision}, and ${[...late, ...this.tabs.map(({ name, open }) => `${name} at ${open.view().revision}`)].join('; ')}. The servers told of ${this.#servers.reported.length - this.#before} faults. ${this.#servers.reported.slice(this.#before).join('\n').slice(0, 1_500)}`,
        }
      await pause(20)
    }
  }
  async finds(): Promise<Found> {
    const { tabs } = this,
      played = this.#played,
      { reported } = this.#servers,
      counts = { lost: 0, saved: 0 },
      says = (wrong: string | undefined): Found => ({ wrong, counts })
    this.outside.becomes(noFaults)
    const { revision, wrong } = await this.settles()
    if (wrong !== undefined) return says(wrong)
    const rows = (
        await this.#servers.place.database.ask(
          'select change_id, connection, revision from change where artifact_id = $1 order by revision',
          [this.id],
        )
      ).map((row) => Schema.decodeUnknownSync(Saved)(row)),
      saved = new Set(rows.map((r) => r.change_id)),
      [first] = tabs
    counts.saved = rows.length
    if (saved.size !== rows.length) return says('One change was saved twice')
    for (const { name, door, open } of tabs) {
      const gone = [...door.sent].filter((change) => !saved.has(change)),
        { toAsk, notices } = open.view()
      counts.lost += gone.length
      if (gone.length > toAsk.length + notices.length)
        return says(
          `${gone.length} changes of ${name} were not saved, and only ${toAsk.length + notices.length} were said: ${gone.join(', ')}`,
        )
    }
    if (first === undefined) return says('There is nobody')
    const here = played.says(first.open.view().reader)
    for (const { name, open } of tabs)
      if (played.says(open.view().reader) !== here)
        return says(`${name} sees another file than ${first.name} at revision ${revision}`)
    for (const server of ['the owner', 'a server that opens it again']) {
      const { door, life } = first,
        theirs = await promised(new Wire(door, new Calls(door, life, nothing), Effect.succeed('')).snapshot(this.id)),
        faults = played.faults(theirs.bytes)
      if (theirs.revision !== revision || played.says(played.type.open(theirs.bytes)) !== here)
        return says(`${server} has another file at revision ${theirs.revision} than the browsers at ${revision}`)
      if (faults.length > 0) return says(`The file has faults: ${faults.slice(0, 3).join('. ')}`)
      await this.moves()
    }
    return says(
      reported.length > this.#before
        ? `The server told of a fault: ${reported.slice(this.#before).join('\n').slice(0, 1_000)}`
        : undefined,
    )
  }
}
