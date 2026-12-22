import { actionClient, recordDetail, type OfficeActionClient } from '@office/core'
import { tables } from '@office/table'
import { contactTables, Contract } from '@office/server'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, good, idIn, joins, makePlace, openOffice, type Caller } from './test-office.ts'

const schema = {
  edit: 'createTable',
  label: 'Roster',
  fields: ['Region', 'Name', 'Note'].map((label, i) => ({
    id: 'f_' + String(i + 1),
    kind: 'text',
    label,
    required: false,
  })),
}
type Connect = (caller: Caller) => OfficeActionClient
async function compare(surface: 'sdk' | 'http' | 'mcp', via: (origin: string) => Connect) {
  const place = await makePlace()
  const firstServer = openOffice(place)
  const { port } = await firstServer.listen({ port: 0 })
  await firstServer.close()
  const origin = 'http://127.0.0.1:' + port
  const office = openOffice(place, { origin, types: [contactTables()] })
  try {
    await office.listen({ port })
    const connect = via(origin)
    const own = await company(office, 'acme')
    const boss = own.boss
    const id = idIn(await boss.do('create', { type: 'records', title: 'Roster', in: own.shared }))
    await boss.edit(id, [schema])
    const agent = await agentOf(await joins(office, own, 'reader', 'viewer'))
    const client = connect(agent)
    const writer = connect(await agentOf(boss))
    const remote = connect(await agentOf((await company(office, 'others')).boss))
    const header = good(await client.act('fetch', { id, what: 'object' }))
    const table = idIn(header.objects?.[0] ?? {})
    const add = (region: string | null, name: string) => ({
      edit: 'addRecord',
      table,
      values: [
        { field: 'f_1', display: region },
        { field: 'f_2', display: name },
        { field: 'f_3', display: 'Omit' },
      ],
    })
    await boss.edit(id, [
      add('West', 'Sam'),
      add('East', 'Sam'),
      add('East', 'Zed'),
      add('East', 'Sam'),
      add(null, 'Ada'),
    ])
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
    const base = good(await client.act('fetch', { id, what: 'object', place: table }))
    const target = idIn(base.objects?.find((item) => item.text === 'West\tSam\tOmit') ?? {})
    const address = table + '/' + target
    const read = { id, what: 'object', place: address } as const
    const grid = { columns: ['f_3', 'f_1'], frozen: 1 }
    const detail = {
      version: 1,
      sections: [
        { label: 'Profile', fields: ['f_2'] },
        { label: 'Area', fields: ['f_1'] },
      ],
    } as const
    const request = { ...read, recordGrid: { ...grid, detail } }
    const profile = good(await client.act('fetch', request))
    const item = profile.objects?.[0]
    record('target', [1, true, true], [profile.objects?.length, item?.id === target, item?.place === address])
    record('sections', detail, item?.record?.detail)
    record(
      'fields',
      [
        ['f_2', 'Sam'],
        ['f_1', 'West'],
      ],
      item?.record?.cells.map((c) => [c.field, c.display]),
    )
    record('omission', ['Sam\tWest', false], [item?.text, JSON.stringify(profile.objects).includes('Omit')])
    const other = good(await writer.act('fetch', { ...read, recordGrid: grid }))
    record(
      'default grid order',
      ['Omit\tWest', true],
      [other.objects?.[0]?.text, other.objects?.[0]?.record?.detail === undefined],
    )
    const original = good(await writer.act('fetch', read))
    record('unchanged', [2, 'West\tSam\tOmit'], [original.revision, original.objects?.[0]?.text])
    refusal('outside organization', 'not_found', await remote.act('fetch', request))
    refusal('table target', 'invalid', await client.act('fetch', { ...request, place: table }))
    refusal('field target', 'invalid', await client.act('fetch', { ...request, place: address + '/f_1' }))
    refusal(
      'sort record',
      'invalid',
      await client.act('fetch', { ...request, recordOrder: [{ field: 'f_1', direction: 'asc' }] }),
    )
    refusal('missing record', 'deleted', await client.act('fetch', { ...request, place: table + '/r_absent' }))
    for (const [name, sections] of [
      [
        'duplicate labels',
        [
          { label: 'A', fields: ['f_2'] },
          { label: 'A', fields: ['f_1'] },
        ],
      ],
      [
        'duplicate fields',
        [
          { label: 'A', fields: ['f_2'] },
          { label: 'B', fields: ['f_2'] },
        ],
      ],
      ['unknown field', [{ label: 'A', fields: ['f_9'] }]],
      ['empty section', [{ label: 'A', fields: [] }]],
      ['missing sections', []],
      ['blank label', [{ label: ' ', fields: ['f_1'] }]],
    ] as const)
      refusal(
        name,
        'invalid',
        await client.act('fetch', { ...request, recordGrid: { ...grid, detail: { version: 1, sections } } }),
      )
    const edit = { edit: 'setField', table, record: target, field: 'f_2', display: 'New' }
    refusal(
      'viewer edit',
      'not_allowed',
      await client.act('edit', {
        id,
        request: profile.request,
        seen: [profile.seen],
        baseRevision: profile.revision,
        edits: [edit],
        changeId: agent.changeId(),
      }),
    )
    const seen = good(await writer.act('fetch', request))
    const change = good(
      writer.prepare('edit', {
        id,
        request: seen.request,
        seen: [seen.seen],
        baseRevision: seen.revision,
        edits: [edit],
        changeId: boss.changeId(),
      }),
    )
    const applied = good(await change.send()),
      retry = good(await change.send())
    record('retry', [3, 3, true], [applied.revision, retry.revision, idIn(applied, 'change') === idIn(retry, 'change')])
    const updated = good(await client.act('fetch', request))
    record('follows updates', [3, 'New\tWest'], [updated.revision, updated.objects?.[0]?.text])
    const file = good(await client.act('download', { id, format: 'records' }))
    const bytes = new Uint8Array(await (await fetch(idIn(file, 'url'))).arrayBuffer())
    const session = good(
      tables.open(bytes, {
        context: () => {
          throw Error('Read only')
        },
      }),
    )
    const row = good(session.page(table)).rows.find((r) => r.id === target)
    record(
      'omitted value survives export',
      ['West', 'New', 'Omit'],
      row?.cells.map((c) => c.display),
    )
    const undone = good(await writer.act('undo', { of: [idIn(applied, 'change')], changeId: boss.changeId() }))
    const restored = good(await client.act('fetch', request))
    record('undo', ['done', 4, 'Sam\tWest'], [undone.status, restored.revision, restored.objects?.[0]?.text])
    process.stdout.write('DETAIL_OBSERVATIONS ' + JSON.stringify(observations) + '\n')
    return observations.map((item) => item.actual)
  } finally {
    await office.close()
    await place.drop()
  }
}
it('T13 reads a private detail layout from the installed client and reopens the full record [cap:RT-39] [cap:RT-39-EXT]', async () => {
  const contract = new Contract()
  for (const installed of [false, true]) {
    const fields = z
      .object({ properties: z.record(z.string(), z.unknown()) })
      .parse(contract.inputOf('fetch', new Set(installed ? ['records'] : []))).properties
    expect(JSON.stringify(fields['recordGrid'] ?? {}).includes('detail')).toBe(installed)
  }
  expect(recordDetail.safeParse({ version: 2, sections: [{ label: 'Profile', fields: ['f_2'] }] }).success).toBe(false)
  await withInstalledClient(async (connect) => {
    expect(await compare('sdk', () => connect)).toContainEqual(['done', 4, 'Sam\tWest'])
  })
}, 120_000)
it('T16 checks versioned detail sections and field projections on HTTP and MCP [cap:RT-39] [cap:RT-39-EXT]', async () => {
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
