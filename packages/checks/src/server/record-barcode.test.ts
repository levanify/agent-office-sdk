import { actionClient, type OfficeActionClient } from '@office/core'
import { tables } from '@office/table'
import { contactTables } from '@office/server'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, good, idIn, joins, makePlace, openOffice, type Caller } from './test-office.ts'

const original = '0036000291452'
const replacement = '4006381333931'
const schema = {
  edit: 'createTable',
  label: 'Stock',
  fields: [{ id: 'f_1', kind: 'barcode', label: 'Code', symbology: 'ean13', required: true }],
}
type Connect = (caller: Caller) => OfficeActionClient
async function compare(surface: 'sdk' | 'http' | 'mcp', via: (origin: string) => Connect) {
  const place = await makePlace()
  const firstServer = openOffice(place)
  const { port } = await firstServer.listen({ port: 0 })
  await firstServer.close()
  const origin = 'http://127.0.0.1:' + port
  const office = openOffice(place, { origin, types: [contactTables({ scalarFields: true })] })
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
    await boss.edit(id, [{ edit: 'addRecord', table, values: [{ field: 'f_1', display: original }] }])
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
    const op = 'records.createTable'
    const spec = good(await writer.act('fetch', { id: 'records', what: 'capabilities', place: op }))
    record('discover EAN-13', true, JSON.stringify(spec.operations).includes('ean13'))
    record(
      'typed column',
      ['barcode', 'ean13'],
      [header.objects?.[0]?.fields?.[0]?.kind, header.objects?.[0]?.fields?.[0]?.symbology],
    )
    const request = { id, what: 'object', place: table } as const
    const rows = async () => good(await client.act('fetch', request))
    const first = await rows()
    const target = idIn(first.objects?.[0] ?? {})
    const state = async (operation: string, rev: number, code: string) => {
      const form = await rows()
      const item = form.objects?.[0]
      const cell = item?.record?.cells[0]
      record(
        operation,
        [rev, true, code, code, code],
        [form.revision, item?.id === target, cell?.value, cell?.display, item?.text],
      )
    }
    await state('leading zeros', 2, original)
    refusal('outside tenant', 'not_found', await remote.act('fetch', request))
    const match = async (value: string | number) =>
      good(
        await client.act('fetch', {
          ...request,
          recordFilter: { mode: 'all', clauses: [{ field: 'f_1', equals: value }] },
        }),
      )
    record('exact filter', true, (await match(original)).objects?.[0]?.id === target)
    const edit = (display: string | null) => ({ edit: 'setField', table, record: target, field: 'f_1', display })
    const change = async (display: string | null) => {
      const seen = good(await writer.act('fetch', { id, what: 'outline' }))
      return good(
        writer.prepare('edit', {
          id,
          edits: [edit(display)],
          baseRevision: seen.revision,
          changeId: boss.changeId(),
          request: seen.request,
          seen: [seen.seen],
        }),
      )
    }
    refusal(
      'viewer write',
      'not_allowed',
      await client.act('edit', {
        id,
        edits: [edit(replacement)],
        baseRevision: first.revision,
        changeId: agent.changeId(),
        request: first.request,
        seen: [first.seen],
      }),
    )
    for (const [label, display] of [
      ['clear required', null],
      ['checksum', '0036000291453'],
      ['too short', '036000291452'],
      ['too long', '00036000291452'],
      ['punctuation', '00360002-1452'],
    ] as const)
      refusal(label, 'invalid', await (await change(display)).send())
    await state('refusals leave original', 2, original)
    const attempt = await change(replacement)
    const sent = good(await attempt.send())
    const again = good(await attempt.send())
    record('write retry', [3, 3, true], [sent.revision, again.revision, idIn(sent, 'change') === idIn(again, 'change')])
    await state('replacement', 3, replacement)
    record('old value gone', 0, (await match(original)).objects?.length)
    const restore = async (change: string) =>
      idIn(good(await writer.act('undo', { of: [change], changeId: boss.changeId() })), 'change')
    const undo = await restore(idIn(sent, 'change'))
    await state('undo', 4, original)
    const exported = good(await client.act('download', { id, format: 'records' }))
    const bytes = new Uint8Array(await (await fetch(idIn(exported, 'url'))).arrayBuffer())
    const session = good(
      tables.open(bytes, {
        context: () => {
          throw Error('Read only')
        },
      }),
    )
    const reopened = good(session.page(table)).rows[0]
    record(
      'independent reopen',
      [true, original, original],
      [reopened?.id === target, reopened?.cells[0]?.display, reopened?.cells[0]?.value],
    )
    await restore(undo)
    await state('redo', 5, replacement)
    process.stdout.write('BARCODE_OBSERVATIONS ' + JSON.stringify(observations) + '\n')
    return observations.map((item) => item.actual)
  } finally {
    await office.close()
    await place.drop()
  }
}
it('T13 preserves a barcode as text across an installed client edit and reopen [cap:RT-09]', async () => {
  await withInstalledClient(async (connect) => {
    expect(await compare('sdk', () => connect)).toContainEqual([true, original, original])
  })
}, 120_000)
it('T16 compares exact EAN-13 validation on HTTP and MCP [cap:RT-09]', async () => {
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
