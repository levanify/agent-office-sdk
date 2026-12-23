import { actionClient, type OfficeActionClient } from '@office/core'
import { contactTables } from '@office/server'
import { tables, type TableEdit } from '@office/table'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, good, idIn, joins, makePlace, openOffice, type Caller } from './test-office.ts'

const options = [
  { id: 'o_1', label: 'Open' },
  { id: 'o_2', label: 'Closed' },
]
const schema = {
  edit: 'createTable',
  label: 'Ledger',
  fields: [
    { id: 'f_1', label: 'Amount', kind: 'currency', currency: 'SGD', precision: 4, required: false },
    { id: 'f_2', label: 'Due', kind: 'date', required: false },
    { id: 'f_3', label: 'Mass', kind: 'decimal', unit: 'kg', precision: 4, required: false },
    { id: 'f_4', label: 'Status', kind: 'choice', multiple: false, options, required: false },
    { id: 'f_5', label: 'Tags', kind: 'choice', multiple: true, options, required: false },
    { id: 'f_6', label: 'Priority', kind: 'rating', maximum: 4, required: false },
    { id: 'f_7', label: 'Paid', kind: 'flag', required: false },
  ],
} satisfies TableEdit
const order = [
  { field: 'f_1', direction: 'asc' },
  { field: 'f_2', direction: 'desc' },
] as const
const cash = '9007199254740993.0090',
  low = '9007199254740993.0009'
const matrix = [
  [cash, '2028-02-29', '-0.0001', 'o_1', 'o_2,o_1', '4', 'false'],
  [null, null, null, null, null, null, null],
  [low, null, null, null, null, null, 'true'],
  [cash, '2029-01-01', null, null, null, null, null],
]
type Connect = (caller: Caller) => OfficeActionClient
async function compare(surface: 'sdk' | 'http' | 'mcp', via: (origin: string) => Connect) {
  const place = await makePlace(),
    first = openOffice(place),
    { port } = await first.listen({ port: 0 })
  await first.close()
  const origin = 'http://127.0.0.1:' + port,
    connect = via(origin)
  const start = () => openOffice(place, { types: [contactTables({ scalarFields: true })], origin })
  let office = start()
  try {
    await office.listen({ port })
    const own = await company(office, 'acme')
    const agent = await agentOf(own.boss),
      viewer = await agentOf(await joins(office, own, 'reader', 'viewer')),
      other = await agentOf(await joins(office, own, 'writer', 'editor'))
    const owner = () => connect(agent.on(office))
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
    const refusal = (operation: string, expected: string, answer: unknown) =>
      record(operation, expected, z.object({ refused: z.string() }).parse(answer).refused)
    const create = { type: 'records', title: 'Billing', in: own.shared } as const
    const id = idIn(good(await owner().act('create', { ...create, changeId: agent.changeId() })))
    async function request(who: Caller, ...edits: TableEdit[]) {
      const client = connect(who)
      const prior = good(await client.act('fetch', { id, what: 'outline' }))
      return good(
        client.prepare('edit', {
          id,
          edits,
          seen: [prior.seen],
          request: prior.request,
          baseRevision: prior.revision,
          exactRevision: true,
          changeId: who.changeId(),
        }),
      )
    }
    const details = good(await owner().act('fetch', { id, what: 'capabilities', place: 'records.createTable' }))
    const input = JSON.stringify(details.operations?.[0]?.schema)
    record(
      'advertised fields',
      true,
      schema.fields.every(({ kind }) => input.includes('"' + kind + '"')),
    )
    refusal('viewer schema', 'not_allowed', await (await request(viewer, schema)).send())
    refusal(
      'blocked reference',
      'invalid',
      await (
        await request(agent, { ...schema, fields: [{ id: 'f_1', label: 'File', required: true, kind: 'file' }] })
      ).send(),
    )
    good(await (await request(agent, schema)).send())
    const header = good(await owner().act('fetch', { id, what: 'object' })).objects?.[0]
    const table = idIn(header ?? {})
    record('field definitions', schema.fields, header?.fields)
    const add = (line: readonly (string | null)[]) =>
      ({
        edit: 'addRecord',
        table,
        values: line.map((display, i) => ({ field: 'f_' + String(i + 1), display })),
      }) satisfies TableEdit
    good(await (await request(agent, ...matrix.map(add))).send())
    const read = { id, what: 'object', place: table } as const
    const rows = async (file = id) => good(await owner().act('fetch', { ...read, id: file })).objects
    const original = await rows()
    const matches = matrix.map(([amount, due]) =>
      original?.find((item) => item.record?.cells[0]?.display === amount && item.record?.cells[1]?.display === due),
    )
    expect(original).toHaveLength(matrix.length)
    const row = idIn(matches[0] ?? {})
    const cells = async (file = id) => (await rows(file))?.find((item) => item.id === row)?.record?.cells
    record(
      'exact values',
      ['9007199254740993.009', '2028-02-29', '-0.0001', 'o_1', 'o_2,o_1', 4, false],
      (await cells())?.map((c) => c.value),
    )
    record(
      'tri state',
      [false, null, true, null],
      matches.map((r) => r?.record?.cells[6]?.value),
    )
    const sorted = { ...read, recordOrder: [...order], limit: 2 }
    const first = good(await owner().act('fetch', sorted))
    const after = idIn(first, 'next')
    refusal(
      'different sort cursor',
      'changed_since',
      await owner().act('fetch', { ...sorted, recordOrder: [order[0]], after }),
    )
    const rest = good(await owner().act('fetch', { ...sorted, after }))
    record(
      'stable decimal date pages',
      [
        [low, null],
        [cash, '2029-01-01'],
        [cash, '2028-02-29'],
        [null, null],
      ],
      [...(first.objects ?? []), ...(rest.objects ?? [])].map((r) => r.record?.cells.slice(0, 2).map((c) => c.display)),
    )
    record(
      'projection does not write',
      [2, 2, true],
      [first.revision, rest.revision, JSON.stringify(await rows()) === JSON.stringify(original)],
    )
    refusal(
      'unknown sort field',
      'invalid',
      await owner().act('fetch', { ...sorted, recordOrder: [{ ...order[0], field: 'f_9' }] }),
    )
    refusal('misplaced order', 'invalid', await owner().act('fetch', { ...sorted, what: 'outline' }))
    const patch = { edit: 'setField', table, record: row, field: 'f_7', display: 'true' } satisfies TableEdit
    for (const [field, display] of [
      ['f_1', '0.00001'],
      ['f_2', '2027-02-29'],
      ['f_4', 'o_1,o_2'],
      ['f_6', '5'],
      ['f_7', 'checked'],
    ] as const) {
      refusal(
        'atomic refusal ' + field,
        'invalid',
        await (await request(agent, patch, { ...patch, field, display })).send(),
      )
    }
    record('refused edits unchanged', true, JSON.stringify(await rows()) === JSON.stringify(original))
    const rename = { edit: 'renameOption', table, field: 'f_4', option: 'o_1', label: 'Pending' } satisfies TableEdit
    refusal('viewer rename', 'not_allowed', await (await request(viewer, rename)).send())
    const stale = await request(other, rename)
    const edit = await request(agent, patch, rename, { ...rename, field: 'f_5' })
    const answer = good(await edit.send()),
      retry = good(await edit.send())
    record(
      'retry once',
      [3, 3, true],
      [answer.revision, retry.revision, idIn(answer, 'change') === idIn(retry, 'change')],
    )
    refusal('concurrent rename', 'changed_since', await stale.send())
    const revised = await cells()
    record(
      'labels and IDs',
      [
        ['Pending', 'o_1'],
        ['Closed, Pending', 'o_2,o_1'],
        ['4', 4],
        ['true', true],
      ],
      revised?.slice(3).map(({ display, value }) => [display, value]),
    )
    const download = good(await owner().act('download', { id, format: 'records' }))
    const bytes = new Uint8Array(await (await fetch(idIn(download, 'url'))).arrayBuffer())
    const session = good(
      tables.open(bytes, {
        context: () => {
          throw Error('Read only')
        },
      }),
    )
    record(
      'SDK export read',
      true,
      good(session.page(table))
        .rows.find((item) => item.id === row)
        ?.cells.every((c, i) => {
          const expected = revised?.[i]
          return expected !== undefined && c.display === expected.display && c.value === expected.value
        }),
    )
    await office.close()
    office = start()
    await office.listen({ port })
    record('restart', true, JSON.stringify(await cells()) === JSON.stringify(revised))
    const back = agent.on(office)
    const upload = good(
      await owner().act('upload', { name: 'Billing.records', size: bytes.length, changeId: back.changeId() }),
    )
    expect(
      (
        await fetch(idIn(upload, 'url'), {
          method: 'PUT',
          body: bytes,
          headers: { 'content-type': 'application/octet-stream' },
        })
      ).status,
    ).toBe(200)
    const copy = idIn(
      good(await owner().act('create', { ...create, from: idIn(upload, 'uploadId'), changeId: back.changeId() })),
    )
    record('import', true, JSON.stringify(await cells(copy)) === JSON.stringify(revised))
    const undo = good(await owner().act('undo', { of: [idIn(answer, 'change')], changeId: back.changeId() }))
    record(
      'undo after restart',
      ['done', true],
      [undo.status, JSON.stringify(await rows()) === JSON.stringify(original)],
    )
    record('independent copy', true, JSON.stringify(await cells(copy)) === JSON.stringify(revised))
    process.stdout.write('SCALAR_OBSERVATIONS ' + JSON.stringify(observations) + '\n')
    return observations.map((item) => item.actual)
  } finally {
    await office.close()
    await place.drop()
  }
}

it('T13 A02 reopens and undoes scalar edits through the installed SDK [cap:RT-02] [cap:RT-03] [cap:RT-04] [cap:CMD-RECORDS-RENAME-OPTION]', async () => {
  await withInstalledClient(async (connect) => {
    expect(await compare('sdk', () => connect)).toContainEqual(['done', true])
  })
}, 120_000)
it('T16 A02 compares scalar reads and revisions on HTTP and MCP [cap:RT-02] [cap:RT-03] [cap:RT-04] [cap:CMD-RECORDS-RENAME-OPTION]', async () => {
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
