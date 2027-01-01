import { actionClient, isRefusal, type CellReply, type OfficeActionClient } from '@office/core'
import type { WorkbookEdit } from '@office/sheet'
import { expect } from 'vitest'
import { Schema } from 'effect'
import { given, importCopy, openFiles, type Files } from './changed-in-office.ts'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, good, idIn, joins, type Caller } from './test-office.ts'

type Edits = readonly WorkbookEdit[]
type Fields = { readonly place: string; readonly [field: string]: unknown }
export interface Reader {
  readonly values: (place: string) => Promise<readonly (readonly unknown[])[]>
  readonly shown: (place: string) => Promise<unknown>
  readonly formulas: (place: string) => Promise<unknown>
  readonly cells: (place: string) => Promise<readonly (readonly CellReply[])[]>
  readonly look: (place: string) => Promise<Readonly<Record<string, unknown>>>
  readonly objects: (ask: Fields) => Promise<readonly Readonly<Record<string, unknown>>[]>
  readonly outline: () => Promise<readonly unknown[]>
  readonly office: () => Promise<Uint8Array>
}
export interface Feature {
  readonly id: `SH-${number}`
  readonly discovers: string
  readonly given: Edits
  readonly change: Edits
  readonly read: (reader: Reader) => Promise<unknown>
  readonly before: unknown
  readonly after: unknown
  readonly besideMoves?: string
  readonly refused: readonly { readonly why: string; readonly edits: Edits; readonly says: string }[]
}
interface Observation {
  readonly surface: string
  readonly operation: string
  readonly expected: unknown
  readonly actual: unknown
}
type Connect = (origin: string) => (who: Caller) => OfficeActionClient
type Ask = (files: Files) => Promise<readonly Feature[]>
const beside = 'Sheet1!Z90'
const outcome = (reply: unknown) => (isRefusal(reply) ? reply.refused : 'ok')

function readerOf(client: OfficeActionClient, who: Caller, id: string): Reader {
  const cells = async (place: string) => good(await client.act('fetch', { id, what: 'content', place })).cells ?? []
  const objects = async (ask: Fields) => good(await client.act('fetch', { id, what: 'object', ...ask })).objects ?? []
  return {
    cells,
    objects,
    values: async (place) => (await cells(place)).map((row) => row.map((cell) => cell.value ?? cell.error ?? null)),
    shown: async (place) =>
      (await cells(place)).map((row) => row.map((cell) => cell.shown ?? cell.value ?? cell.error ?? null)),
    formulas: async (place) => (await cells(place)).map((row) => row.map((cell) => cell.formula ?? null)),
    look: async (place) => {
      const at = place.lastIndexOf('!'),
        [found] = await objects({ place: `${place.slice(0, at)}!@formats:${place.slice(at + 1)}` }),
        text = found?.text
      return Schema.decodeUnknownSync(Schema.Record(Schema.String, Schema.Unknown))(
        JSON.parse(Schema.decodeUnknownSync(Schema.String)(text)),
      )
    },
    outline: async () => good(await client.act('fetch', { id, what: 'outline' })).outline ?? [],
    office: async () => given(who, id),
  }
}
async function exercise(surface: string, connect: Connect, ask: Ask): Promise<readonly Observation[]> {
  const files = await openFiles()
  try {
    const { acme, boss, mia, office, origin } = files,
      reach = connect(origin),
      who = await agentOf(mia),
      viewer = await agentOf(await joins(office, acme, 'reader', 'viewer')),
      other = await company(office, 'other'),
      stranger = await agentOf(other.boss),
      elsewhere = idIn(await other.boss.do('create', { type: 'spreadsheet', title: 'Own', in: other.shared })),
      client = reach(who),
      rows: Observation[] = []
    for (const feature of await ask(files)) {
      const { id: capability, change, before, after, discovers } = feature
      const check = (operation: string, expected: unknown, actual: unknown): void => {
        const name = `${capability} ${operation}`
        expect(actual, `${surface} ${name}`).toEqual(expected)
        rows.push({ surface, operation: name, expected, actual })
      }
      const id = idIn(await boss.do('create', { type: 'spreadsheet', title: capability, in: acme.shared }))
      for (const edit of feature.given) await boss.edit(id, [edit])
      const prepared = async (
        edits: Edits,
        more: Readonly<Record<string, unknown>> = {},
        [caller, reads]: readonly [Caller, string] = [who, id],
      ) => {
        const view = good(await reach(caller).act('fetch', { id: reads, what: 'outline' }))
        return {
          id,
          request: view.request,
          seen: [view.seen],
          baseRevision: view.revision,
          changeId: caller.changeId(),
          edits: [...edits],
          ...more,
        }
      }
      const reader = readerOf(client, who, id),
        read = () => feature.read(reader),
        neighbour = (at = beside) => reader.values(at),
        moved = feature.besideMoves ?? beside,
        writeBeside = (value: number) => boss.edit(id, [{ edit: 'setCells', at: beside, values: [[value]] }])
      const place = { id, what: 'capabilities', place: discovers } as const
      const [offered] = good(await client.act('fetch', place)).operations ?? []
      check(
        'discovery',
        [discovers, 'editor', 'allowed', 'denied'],
        [
          offered?.id,
          offered?.role,
          offered?.permission,
          good(await reach(viewer).act('fetch', place)).operations?.[0]?.permission,
        ],
      )
      check('start', before, await read())
      check('stranger reads', 'not_found', outcome(await reach(stranger).act('fetch', { id, what: 'content' })))
      const asStranger = await prepared(change, {}, [stranger, elsewhere]),
        asViewer = await prepared(change, {}, [viewer, id])
      check('stranger edits', 'not_found', outcome(await reach(stranger).act('edit', asStranger)))
      check('viewer edits', 'not_allowed', outcome(await reach(viewer).act('edit', asViewer)))
      for (const { why, edits, says } of feature.refused)
        check(
          why,
          says,
          outcome(
            await client.act(
              'edit',
              await prepared([{ edit: 'setCells', at: beside, values: [['Never saved']] }, ...edits]),
            ),
          ),
        )
      const stale = await prepared(change, { exactRevision: true })
      await writeBeside(1)
      check('stale revision', 'changed_since', outcome(await client.act('edit', stale)))
      check('nothing refused was saved', [before, [[1]]], [await read(), await neighbour()])
      const pending = good(client.prepare('edit', await prepared(change)))
      await writeBeside(2)
      const sent = good(await pending.send()),
        again = good(await pending.send())
      check(
        'edit beside another writer, sent twice',
        [true, after, [[2]]],
        [sent.change === again.change, await read(), await neighbour(moved)],
      )
      const undone = good(await client.act('undo', { of: [idIn(sent, 'change')], changeId: who.changeId() }))
      check('undo', [before, [[2]]], [await read(), await neighbour()])
      good(await client.act('undo', { of: [idIn(undone, 'change')], changeId: who.changeId() }))
      check('redo', [after, [[2]]], [await read(), await neighbour(moved)])
      const copy = await importCopy(who, id, 'xlsx', await reader.office(), acme.shared)
      check('reopened from XLSX', after, await feature.read(readerOf(client, who, copy)))
    }
    process.stdout.write(`SHEET_ROWS ${JSON.stringify(rows)}\n`)
    return rows
  } finally {
    await files.close()
  }
}
const results = (rows: readonly Observation[]) => rows.map(({ operation, actual }) => ({ operation, actual }))
export const throughInstalledClient = async (ask: Ask): Promise<number> =>
  withInstalledClient(async (connect) => (await exercise('sdk', () => connect, ask)).length)
export async function overHttpAndMcp(ask: Ask): Promise<number> {
  const http = await exercise(
      'http',
      (origin) => (who) => actionClient((name, body) => overHttp(who, origin).caller.send(name, body)),
      ask,
    ),
    mcp = await exercise(
      'mcp',
      (origin) => (who) => actionClient((name, body) => overMcp(who, origin).send(name, body)),
      ask,
    )
  expect(results(mcp)).toEqual(results(http))
  return mcp.length
}
