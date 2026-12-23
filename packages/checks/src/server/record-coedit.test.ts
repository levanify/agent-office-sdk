import { actionClient, type OfficeActionClient } from '@office/core'
import { contactTables } from '@office/server'
import { tables } from '@office/table'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, good, idIn, joins, makePlace, openOffice, type Caller } from './test-office.ts'

const denied = z.object({ refused: z.string() })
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
    probe = openOffice(place),
    { port } = await probe.listen({ port: 0 })
  await probe.close()
  const origin = 'http://127.0.0.1:' + port,
    connect = via(origin)
  const office = openOffice(place, { types: [contactTables()], origin })
  try {
    await office.listen({ port })
    const own = await company(office, 'acme')
    const account = async (caller: Caller) => {
      const who = await agentOf(caller)
      return { who, client: connect(who) }
    }
    const first = await account(own.boss),
      second = await account(await joins(office, own, 'second', 'editor')),
      reader = await account(await joins(office, own, 'reader', 'viewer')),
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
    const { client, who } = first
    const create = { type: 'records', title: 'Directory', in: own.shared } as const
    const id = idIn(good(await client.act('create', { ...create, changeId: who.changeId() })))
    await own.boss.edit(id, [
      {
        edit: 'createTable',
        label: 'Contacts',
        fields: [
          { id: 'f_1', label: 'Name', kind: 'text', required: true },
          { id: 'f_2', label: 'Email', kind: 'email', required: false },
        ],
      },
    ])
    const table = idIn(good(await client.act('fetch', { id, what: 'object' })).objects?.[0] ?? {})
    const read = async (source: Agent, file = id) =>
      good(await source.client.act('fetch', { id: file, what: 'object', place: table }))
    const add = { edit: 'addRecord', table, values: [{ field: 'f_1', display: 'North' }] }
    const prepare = async (
      source: Agent,
      edit: { readonly edit: string; readonly [key: string]: unknown },
      exactRevision = false,
    ) => good(source.client.prepare('edit', { ...(await proposal(source, id, edit)), exactRevision }))
    const decline = async (
      label: string,
      source: Agent,
      edit: { readonly edit: string; readonly [key: string]: unknown },
      reason: string,
    ) => refusal(label, reason, await (await prepare(source, edit)).send())
    const twice = async (label: string, send: Awaited<ReturnType<typeof prepare>>, revision: number) => {
      const applied = good(await send.send())
      const repeat = good(await send.send())
      record(
        label,
        [revision, revision, true],
        [applied.revision, repeat.revision, idIn(applied, 'change') === idIn(repeat, 'change')],
      )
      return idIn(applied, 'change')
    }
    const reverse = async (change: string) =>
      idIn(good(await client.act('undo', { of: [change], changeId: who.changeId() })), 'change')
    for (const command of ['addRecord', 'setField', 'deleteRecord']) {
      const op = 'records.' + command
      const spec = good(await client.act('fetch', { id: 'records', what: 'capabilities', place: op }))
      record(
        command + ' discovery',
        [[op, 'requires_file']],
        spec.operations?.map((item) => [item.id, item.permission]),
      )
    }
    refusal('foreign table', 'not_found', await outside.client.act('fetch', { id, what: 'object', place: table }))
    await decline('addRecord viewer', reader, add, 'not_allowed')
    await decline('addRecord required', first, { ...add, values: [{ field: 'f_1', display: null }] }, 'invalid')
    record('addRecord unchanged', 1, (await read(second)).revision)
    const created = await twice('addRecord retry', await prepare(first, add), 2)
    const row = idIn((await read(second)).objects?.[0] ?? {})
    const snapshot = async (label: string, revision: number, expected: readonly (string | null)[]) => {
      const current = await read(second)
      record(
        label,
        [revision, expected.length === 0 ? [] : [[true, ...expected]]],
        [
          current.revision,
          current.objects?.map((r) => [r.id === row, ...(r.record?.cells.map((c) => c.display) ?? [])]),
        ],
      )
    }
    const reopened = async (label: string, revision: number, expected: readonly (string | null)[]) => {
      const exported = good(await client.act('download', { id, format: 'records' }))
      const response = await fetch(idIn(exported, 'url'))
      expect(response.status).toBe(200)
      const bytes = new Uint8Array(await response.arrayBuffer())
      const session = good(
        tables.open(bytes, {
          context: () => {
            throw Error('Read only')
          },
        }),
      )
      const rows = good(session.page(table)).rows
      record(
        label,
        [revision, expected.length === 0 ? [] : [[true, ...expected]]],
        [exported.revision, rows.map((r) => [r.id === row, ...r.cells.map((c) => c.display)])],
      )
      return bytes
    }
    const initial = ['North', null]
    await reopened('addRecord reopened', 2, initial)
    const absent = await reverse(created)
    await snapshot('addRecord undo', 3, [])
    await reverse(absent)
    await snapshot('addRecord redo', 4, initial)
    const name = { edit: 'setField', table, record: row, field: 'f_1', display: 'South' }
    const mail = { ...name, field: 'f_2', display: 'team@example.org' }
    const remove = { edit: 'deleteRecord', table, record: row }
    await decline('setField viewer', reader, name, 'not_allowed')
    await decline('setField invalid', first, { ...mail, display: 'broken' }, 'invalid')
    await decline('deleteRecord viewer', reader, remove, 'not_allowed')
    await decline('deleteRecord invalid', first, { ...remove, record: 'bad' }, 'invalid')
    await snapshot('setField and deleteRecord unchanged', 4, initial)
    const update = await prepare(second, mail)
    const exact = await prepare(second, mail, true)
    const clashing = await prepare(second, { ...name, display: 'Lost' })
    const removing = await prepare(second, remove)
    const renamed = await twice('setField retry', await prepare(first, name), 5)
    refusal('setField exact revision', 'changed_since', await exact.send())
    refusal('setField collision', 'changed_since', await clashing.send())
    refusal('deleteRecord collision', 'changed_since', await removing.send())
    await snapshot('setField winner', 5, ['South', null])
    await twice('setField independent retry', update, 6)
    const both = ['South', mail.display]
    await snapshot('setField convergence', 6, both)
    const bytes = await reopened('setField reopened', 6, both)
    const undone = await reverse(renamed)
    await snapshot('setField independent undo', 7, ['North', mail.display])
    await reverse(undone)
    await snapshot('setField redo', 8, both)
    const removed = await twice('deleteRecord retry', await prepare(first, remove), 9)
    await reopened('deleteRecord reopened', 9, [])
    await decline('deleteRecord missing', second, remove, 'deleted')
    await snapshot('deleteRecord unchanged', 9, [])
    const restored = await reverse(removed)
    await snapshot('deleteRecord undo', 10, both)
    await reverse(restored)
    await snapshot('deleteRecord redo', 11, [])
    const from = await upload(first, bytes)
    const copy = idIn(good(await client.act('create', { ...create, from, changeId: who.changeId() })))
    const imported = await read(second, copy)
    record(
      'independent import',
      [true, 0, [[true, ...both]]],
      [
        copy !== id,
        imported.revision,
        imported.objects?.map((r) => [r.id === row, ...(r.record?.cells.map((c) => c.display) ?? [])]),
      ],
    )
    await snapshot('deleteRecord still removed', 11, [])
    process.stdout.write('COEDIT_OBSERVATIONS ' + JSON.stringify(observations) + '\n')
    return observations.map((r) => r.actual)
  } finally {
    await office.close()
    await place.drop()
  }
}

it('T13 E08 merges disjoint record updates and rejects overlapping writes through an installed typed client [cap:RT-41] [cap:CMD-RECORDS-ADD-RECORD] [cap:CMD-RECORDS-SET-FIELD] [cap:CMD-RECORDS-DELETE-RECORD]', async () => {
  await withInstalledClient(async (connect) => {
    expect(await compare('sdk', () => connect)).toContainEqual([6, [[true, 'South', 'team@example.org']]])
  })
}, 120_000)

it('T16 E08 merges disjoint record updates and rejects overlapping writes over HTTP and MCP [cap:RT-41] [cap:CMD-RECORDS-ADD-RECORD] [cap:CMD-RECORDS-SET-FIELD] [cap:CMD-RECORDS-DELETE-RECORD]', async () => {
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
