import { actionClient, type OfficeActionClient } from '@office/core'
import { contactTables } from '@office/server'
import { tables } from '@office/table'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, good, idIn, joins, makePlace, openOffice, type Caller } from './test-office.ts'

const fields = [
  { id: 'f_1', kind: 'email', label: 'Work', required: true },
  { id: 'f_2', kind: 'phone', label: 'Call', required: false },
  { id: 'f_3', kind: 'url', label: 'Site', required: false },
  { id: 'f_4', kind: 'text', label: 'Notes', required: false },
]
const text = 'Björk, "L"\n東京'
const original = [
  { field: 'f_1', kind: 'email', display: 'A@EXAMPLE.org', value: 'A@example.org' },
  { field: 'f_2', kind: 'phone', display: '+65 1234-5678', value: '+6512345678' },
  { field: 'f_3', kind: 'url', display: null, value: null },
  { field: 'f_4', kind: 'text', display: text, value: text },
]
const updated = [
  { field: 'f_1', kind: 'email', display: 'new@example.org', value: 'new@example.org' },
  ...original.slice(1),
]
const schema = { edit: 'createTable', label: 'Friends', fields }
const denied = z.object({ refused: z.string() })
const header = z.object({ id: z.string(), text: z.string(), fields: z.array(z.unknown()) })
const row = z.object({ id: z.string(), record: z.object({ table: z.string(), cells: z.array(z.unknown()) }) })
type Connect = (who: Caller) => OfficeActionClient
type Agent = { readonly who: Caller; readonly client: OfficeActionClient }

async function proposal(
  { who, client }: Agent,
  id: string,
  edit: { readonly edit: string; readonly [key: string]: unknown },
) {
  const read = good(await client.act('fetch', { id, what: 'outline' }))
  return {
    id,
    request: read.request,
    seen: [read.seen],
    baseRevision: read.revision,
    exactRevision: true,
    changeId: who.changeId(),
    edits: [edit],
  }
}

async function upload({ who, client }: Agent, bytes: Uint8Array) {
  const target = good(
    await client.act('upload', { name: 'People.records', size: bytes.length, changeId: who.changeId() }),
  )
  const put = await fetch(idIn(target, 'url'), {
    method: 'PUT',
    body: new Uint8Array(bytes),
    headers: { 'content-type': 'application/octet-stream' },
  })
  expect(put.status).toBe(200)
  return idIn(target, 'uploadId')
}

async function compare(surface: 'sdk' | 'http' | 'mcp', via: (origin: string) => Connect) {
  const place = await makePlace(),
    first = openOffice(place),
    { port } = await first.listen({ port: 0 })
  await first.close()
  const origin = 'http://127.0.0.1:' + port,
    connect = via(origin)
  const start = () => openOffice(place, { types: [contactTables()], origin })
  let office = start()
  try {
    await office.listen({ port })
    const own = await company(office, 'acme')
    const account = async (who: Caller) => {
      const agent = await agentOf(who)
      return () => {
        const who = agent.on(office)
        return { who, client: connect(who) }
      }
    }
    const owner = await account(own.boss),
      other = await account(await joins(office, own, 'second', 'editor'))
    const reader = await account(await joins(office, own, 'reader', 'viewer')),
      outside = await account((await company(office, 'elsewhere')).boss)
    const observations: {
      readonly surface: string
      readonly operation: string
      readonly expected: unknown
      readonly actual: unknown
    }[] = []
    const record = (operation: string, expected: unknown, actual: unknown) => {
      expect(actual).toEqual(expected)
      observations.push({ surface, operation, expected, actual })
    }
    const refusal = (operation: string, expected: string, result: unknown) =>
      record(operation, expected, denied.parse(result).refused)
    const { who, client } = owner()
    const op = 'records.createTable'
    const capabilities = good(await client.act('fetch', { id: 'records', what: 'capabilities', place: op }))
    record(
      'discover table creation',
      [[op, 'requires_file']],
      capabilities.operations?.map((item) => [item.id, item.permission]),
    )
    const create = { type: 'records', title: 'People', in: own.shared } as const
    const id = idIn(good(await client.act('create', { ...create, changeId: who.changeId() })))
    refusal(
      'viewer createTable',
      'not_allowed',
      await reader().client.act('edit', await proposal(reader(), id, schema)),
    )
    refusal('foreign schema', 'not_found', await outside().client.act('fetch', { id, what: 'object' }))
    refusal(
      'duplicate field',
      'invalid',
      await client.act('edit', await proposal(owner(), id, { ...schema, fields: [...fields, ...fields] })),
    )
    refusal(
      'table label over 256 characters',
      'invalid',
      await client.act('edit', await proposal(owner(), id, { ...schema, label: 'a'.repeat(257) })),
    )
    const staleSchema = await proposal(other(), id, schema)
    const request = good(client.prepare('edit', await proposal(owner(), id, schema)))
    const applied = good(await request.send()),
      retried = good(await request.send())
    record(
      'createTable retry',
      [1, 1, true],
      [applied.revision, retried.revision, idIn(applied, 'change') === idIn(retried, 'change')],
    )
    refusal('concurrent createTable', 'changed_since', await other().client.act('edit', staleSchema))
    async function inspect(file: string) {
      const reply = good(await owner().client.act('fetch', { id: file, what: 'object' }))
      return z.tuple([header]).parse(reply.objects)[0]
    }
    const firstHeader = await inspect(id),
      table = firstHeader.id
    record(
      'one table after retry',
      { label: 'Friends', fields },
      { label: firstHeader.text, fields: firstHeader.fields },
    )
    const add = {
      edit: 'addRecord',
      table,
      values: original.filter((cell) => cell.display !== null).map(({ field, display }) => ({ field, display })),
    }
    const added = good(await client.act('edit', await proposal(owner(), id, add)))
    expect(added.revision).toBe(2)
    async function read(file: string) {
      const reply = good(await other().client.act('fetch', { id: file, what: 'object', place: table }))
      const [entry] = z.tuple([row]).parse(reply.objects)
      expect(entry.record.table).toBe(table)
      return { revision: reply.revision, row: entry.id, cells: entry.record.cells }
    }
    const before = await read(id)
    record('typed values', original, before.cells)
    const patch = { edit: 'setField', table, record: before.row, field: 'f_1', display: 'new@example.org' }
    const stale = await proposal(other(), id, { ...patch, display: 'stale@example.org' })
    const saved = good(await client.act('edit', await proposal(owner(), id, patch)))
    refusal('second writer', 'changed_since', await other().client.act('edit', stale))
    const winner = await read(id)
    record('winner visible to other writer', [3, updated], [winner.revision, winner.cells])
    const download = { id, format: 'records' } as const
    refusal('foreign export', 'not_found', await outside().client.act('download', download))
    refusal('selected export', 'invalid', await client.act('download', { ...download, place: table }))
    refusal('numbers only', 'invalid', await client.act('download', { ...download, numbersOnly: true }))
    refusal('viewer history', 'not_allowed', await reader().client.act('download', { ...download, revision: 2 }))
    async function exported(agent: Agent, revision?: number) {
      const link = good(
        await agent.client.act('download', { ...download, ...(revision === undefined ? {} : { revision }) }),
      )
      const response = await fetch(idIn(link, 'url'))
      expect(response.status).toBe(200)
      expect(response.headers.get('content-disposition')).toContain('.records')
      const bytes = new Uint8Array(await response.arrayBuffer())
      const opened = good(
        tables.open(bytes, {
          context: () => {
            throw Error('No edits during a read')
          },
        }),
      )
      const [entry] = good(opened.page(table)).rows
      expect(entry?.id).toBe(before.row)
      return { bytes, revision: link.revision, cells: entry?.cells }
    }
    const history = await exported(owner(), 2)
    record('editor past revision', [2, original], [history.revision, history.cells])
    const visible = await exported(reader())
    record('viewer export', [3, updated], [visible.revision, visible.cells])
    await office.close()
    office = start()
    await office.listen({ port })
    const persisted = await inspect(id)
    record('schema after restart', [true, fields], [persisted.id === table, persisted.fields])
    const after = await read(id)
    record('contact after restart', [3, true, updated], [after.revision, after.row === before.row, after.cells])
    const back = owner()
    const from = await upload(back, visible.bytes)
    const copy = idIn(
      good(await back.client.act('create', { ...create, from, title: 'Reopened', changeId: back.who.changeId() })),
    )
    const restored = await inspect(copy)
    record(
      'independent schema',
      [true, true, 'Friends', fields],
      [copy !== id, restored.id === table, restored.text, restored.fields],
    )
    const reopened = await read(copy)
    record('reopened contact', [0, true, updated], [reopened.revision, reopened.row === before.row, reopened.cells])
    const malformed = await upload(back, visible.bytes.slice(0, -1))
    refusal(
      'truncated import',
      'invalid',
      await back.client.act('create', {
        ...create,
        from: malformed,
        title: 'Truncated',
        changeId: back.who.changeId(),
      }),
    )
    const undo = good(await back.client.act('undo', { of: [idIn(saved, 'change')], changeId: back.who.changeId() }))
    const undone = await read(id)
    record(
      'undo after restart',
      ['done', 4, true, original],
      [undo.status, undone.revision, undone.row === before.row, undone.cells],
    )
    record('copy remains independent', updated, (await read(copy)).cells)
    const last = good(await back.client.act('edit', await proposal(back, copy, { ...schema, label: 'a'.repeat(256) })))
    const extra = good(await back.client.act('fetch', { id: copy, what: 'object' }))
    record(
      'table label at 256 characters',
      [1, 2, true],
      [last.revision, extra.objects?.length, extra.objects?.some((item) => item.text === 'a'.repeat(256))],
    )
    const revert = good(await back.client.act('undo', { of: [idIn(last, 'change')], changeId: back.who.changeId() }))
    const remaining = await inspect(copy)
    record('undo table creation', ['done', true, fields], [revert.status, remaining.id === table, remaining.fields])
    process.stdout.write('CONTACT_OBSERVATIONS ' + JSON.stringify(observations) + '\n')
    return observations.map((row) => row.actual)
  } finally {
    await office.close()
    await place.drop()
  }
}

it('T13 A02 reopens concurrent contact edits through an installed typed client [cap:RT-01] [cap:CMD-RECORDS-CREATE-TABLE]', async () => {
  await withInstalledClient(async (connect) => {
    expect(await compare('sdk', () => connect)).toContainEqual([0, true, updated])
  })
}, 120_000)

it('T16 A02 reopens concurrent contact edits over HTTP and MCP [cap:RT-01] [cap:CMD-RECORDS-CREATE-TABLE]', async () => {
  const http = await compare(
    'http',
    (origin) => (who) => actionClient((name, body) => overHttp(who, origin).caller.send(name, body)),
  )
  const mcp = await compare(
    'mcp',
    (origin) => (who) => actionClient((name, body) => overMcp(who, origin).send(name, body)),
  )
  expect(mcp).toEqual(http)
}, 120_000)
