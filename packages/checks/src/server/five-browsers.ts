import type { ArtifactType, RawEdit } from '@office/core'
import type { HasMargin } from '@office/draw'
import { Lifetime } from '@office/draw/editor'
import { joinedTypes, type Office } from '@office/server'
import { z } from 'zod'
import { Calls } from '../../../react/src/connection/calls.ts'
import { FileConnection } from '../../../react/src/connection/file-connection.ts'
import { Wire } from '../../../react/src/connection/wire.ts'
import type { FileKind } from '@office/core'
import type { Turns } from '../long-runs/turns.ts'
import { FaultyDoor, noFaults, pause, type Faults } from './faulty-door.ts'
import { company, idIn, joins, makePlace, openOffice, type Caller, type Company, type Place } from './test-office.ts'

export interface Played<Reader extends HasMargin, Writer extends Reader> {
  readonly kind: FileKind
  readonly type: ArtifactType<string, Reader, Writer>
  readonly file: { readonly name: string; readonly bytes: Uint8Array }
  readonly next: (turns: Turns, reader: Reader) => RawEdit
  readonly says: (reader: Reader) => string
  readonly faults: (snapshot: Uint8Array) => readonly string[]
}
interface Tab<Reader extends HasMargin, Writer extends Reader> { readonly name: string; readonly door: FaultyDoor; readonly life: Lifetime; readonly open: FileConnection<Reader, Writer>; readonly calls: Calls }
export interface LiveRan { readonly wrong: string | undefined; readonly counts: Readonly<Record<string, number>> }
const usual: Faults = { lost: 0.002, doubled: 0.05, cut: 0.01, delay: 12 }, longestWait = 60_000, names = ['ann', 'ben', 'cas', 'dan'] as const
const Saved = z.object({ change_id: z.string(), connection: z.string().nullable(), revision: z.coerce.number() })
const nothing = (): void => undefined

export class Servers {
  readonly place: Place
  readonly offices: readonly [Office, Office]
  readonly people: readonly Caller[]
  readonly company: Company
  readonly reported: string[]
  private constructor(place: Place, offices: readonly [Office, Office], acme: Company, people: readonly Caller[], reported: string[]) { this.place = place; this.offices = offices; this.company = acme; this.people = people; this.reported = reported }
  static async start(): Promise<Servers> {
    const place = await makePlace(), types = await joinedTypes(new URL('../../../draw/fonts/', import.meta.url)), reported: string[] = []
    const opens = (server: string): Office => openOffice(place, { types, server, report: (error) => { reported.push(error instanceof Error ? error.stack ?? error.message : JSON.stringify(error)) } }), offices = [opens('one'), opens('two')] as const, acme = await company(offices[0], 'acme'), people: Caller[] = [acme.boss]
    for (const name of names) people.push(await joins(offices[0], acme, name, 'editor'))
    return new Servers(place, offices, acme, people, reported)
  }
  async close(): Promise<void> { for (const office of this.offices) await office.close(); await this.place.drop() }
}
async function begins(servers: Servers, { kind, file }: Pick<Played<never, never>, 'kind' | 'file'>): Promise<string> {
  const { boss, shared } = servers.company, sent = await boss.do('upload', { name: file.name, size: file.bytes.length }), url = new URL(idIn(sent, 'url'))
  await servers.offices[0].http.fetch(new Request(url, { method: 'PUT', body: new Uint8Array(file.bytes), headers: { 'content-type': 'application/octet-stream' } }), {})
  return idIn(await boss.do('create', { type: kind, title: 'Live', from: idIn(sent, 'uploadId'), in: shared }))
}

export async function runFiveBrowsers<Reader extends HasMargin, Writer extends Reader>(servers: Servers, turns: Turns, length: number, played: Played<Reader, Writer>): Promise<LiveRan> {
  const { place, offices, people, reported } = servers, id = await begins(servers, played), state = { owner: 0, faults: noFaults }, where = (): Office => offices[state.owner % 2 === 0 ? 0 : 1], roll = (most: number): number => Math.floor(turns.next() * most)
  const counts = { edits: 0, refusedHere: 0, byServer: 0, undone: 0, cuts: 0, moves: 0, lost: 0, saved: 0 }, tabs: Tab<Reader, Writer>[] = [], before = reported.length
  for (const [i, person] of people.entries()) {
    const door = new FaultyDoor(person.key, turns.seed * 31 + i, where, () => state.faults), life = new Lifetime(), calls = new Calls(door, life, nothing), name = names[i - 1] ?? 'boss'
    const wire = new Wire(door, calls, async () => z.object({ ticket: z.string() }).parse(JSON.parse(await (await calls.send({ method: 'POST', path: '/v1/ticket', body: '{}' })).text())).ticket)
    tabs.push({ name, door, life, calls, open: new FileConnection<Reader, Writer>({ type: played.type, wire, id, kind: played.kind, snapshot: await wire.snapshot(id), me: { id: name, name, colour: '#1f5eff', connection: name }, serverDoes: undefined, toReview: nothing, toApprove: nothing, openFile: nothing, othersChanged: nothing, placed: nothing, titled: nothing, mayLess: nothing, endedFor: nothing, onlyReads: () => false, stopped: nothing, kept: [] }) })
  }
  const moves = async (): Promise<void> => { await place.database.ask("update artifact set server_until = now() - interval '1 second' where id = $1", [id]); state.owner++ }
  const restless = (): readonly string[] => tabs.flatMap(({ name, open }) => { const { line, waiting, unfinished, ended } = open.view(); return line === 'connected' && waiting === 0 && unfinished === 0 && ended === undefined ? [] : [`${name}: ${line}, ${waiting} waiting, ${unfinished} unfinished, ${ended ?? 'open'}`] })
  const isLevel = (revision: number): boolean => tabs.every(({ open }) => open.view().revision === revision)
  const settles = async (): Promise<{ readonly revision: number; readonly wrong: string | undefined }> => {
    for (const from = Date.now(); ;) {
      const [head] = await place.database.ask('select revision from artifact where id = $1', [id]), revision = Number(head?.['revision']), late = restless()
      if (late.length === 0 && isLevel(revision)) return { revision, wrong: undefined }
      if (Date.now() - from > longestWait) return { revision, wrong: `After ${longestWait / 1_000} s without faults the server is at ${revision}, and ${[...late, ...tabs.map(({ name, open }) => `${name} at ${open.view().revision}`)].join('; ')}` }
      await pause(20)
    }
  }
  const finds = async (): Promise<string | undefined> => {
    state.faults = noFaults
    const { revision, wrong } = await settles()
    if (wrong !== undefined) return wrong
    const rows = (await place.database.ask('select change_id, connection, revision from change where artifact_id = $1 order by revision', [id])).map((row) => Saved.parse(row)), saved = new Set(rows.map((r) => r.change_id)), [first] = tabs
    counts.saved = rows.length
    if (saved.size !== rows.length) return 'One change was saved twice'
    for (const { name, door, open } of tabs) {
      const gone = [...door.sent].filter((change) => !saved.has(change)), { toAsk, notices } = open.view()
      counts.lost += gone.length
      if (gone.length > toAsk.length + notices.length) return `${gone.length} changes of ${name} were not saved, and only ${toAsk.length + notices.length} were said: ${gone.join(', ')}`
    }
    if (first === undefined) return 'There is nobody'
    const here = played.says(first.open.view().reader)
    for (const { name, open } of tabs) if (played.says(open.view().reader) !== here) return `${name} sees another file than ${first.name} at revision ${revision}`
    for (const server of ['the owner', 'a server that opens it again']) {
      const { door, life } = first, theirs = await new Wire(door, new Calls(door, life, nothing), () => Promise.resolve('')).snapshot(id), faults = played.faults(theirs.bytes)
      if (theirs.revision !== revision || played.says(played.type.open(theirs.bytes)) !== here) return `${server} has another file at revision ${theirs.revision} than the browsers at ${revision}`
      if (faults.length > 0) return `The file has faults: ${faults.slice(0, 3).join('. ')}`
      await moves()
    }
    return reported.length > before ? `The server told of a fault: ${reported.slice(before).join('\n').slice(0, 1_000)}` : undefined
  }
  try {
    state.faults = usual
    for (const step of turns.steps(length)) {
      const what = roll(100), tab = tabs[roll(tabs.length)]
      if (tab === undefined) continue
      if (what < 74) {
        const edit = played.next(turns, tab.open.view().reader), made = tab.open.edit([edit], 'An edit')
        turns.say(`${tab.name} ${JSON.stringify(edit)}${made === undefined ? '' : ` refused at once: ${made.refusal.message}`}`)
        if (made === undefined) counts.edits++; else counts.refusedHere++
      } else if (what < 82) {
        const edit = played.next(turns, tab.open.view().reader), reply = await servers.company.boss.on(where()).tryEdit(id, [edit])
        turns.say(`server ${JSON.stringify(edit)}${'refused' in reply ? ` refused: ${String(reply['message'])}` : ''}`)
        counts.byServer++
      } else if (what < 88) { turns.say(`${tab.name} undo`); void tab.open.undo(); counts.undone++ }
      else if (what < 92) { turns.say(`${tab.name} redo`); void tab.open.redo() }
      else if (what < 96) { turns.say(`${tab.name} loses the line`); tab.door.cut(); counts.cuts++ }
      else if (what < 98) { turns.say('another server takes the file'); await moves(); tab.door.cut(); counts.moves++ }
      await pause(step % 7 === 0 ? 60 : roll(15))
    }
    return { wrong: await finds(), counts }
  } finally { for (const { open, life } of tabs) { open.close(); life.close() } }
}
