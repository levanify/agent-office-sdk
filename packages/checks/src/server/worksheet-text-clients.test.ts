import { Schema } from 'effect'
import { Browser } from './browser.ts'
import { actionClient, isRefusal, type OfficeActionClient } from '@office/core'
import { expect, it } from 'vitest'
import { openFiles, sheetWith } from './changed-in-office.ts'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { askMcp, overMcp } from './over-mcp.ts'
import { agentOf, company, good, idIn, joins, numberIn, type Caller } from './test-office.ts'

type Connect = (who: Caller) => OfficeActionClient
async function inspect(surface: 'sdk' | 'http' | 'mcp', access: (origin: string) => Connect) {
  const files = await openFiles()
  try {
    const { boss, mia, office, acme, origin } = files
    const actor = await agentOf(mia),
      connect = access(origin),
      viewer = connect(await agentOf(await joins(office, acme, 'viewer', 'viewer')))
    const who = connect(actor),
      foreign = connect(await agentOf((await company(office, 'outside')).boss))
    const rows: {
      readonly surface: string
      readonly operation: string
      readonly expected: unknown
      readonly actual: unknown
    }[] = []
    function check(operation: string, expected: unknown, actual: unknown) {
      expect(actual, surface + ' ' + operation).toEqual(expected)
      rows.push({ surface, operation, expected, actual })
    }

    const nested = Schema.Struct({
      properties: Schema.Record(Schema.String, Schema.Struct({ enum: Schema.Array(Schema.String) })),
    })
    const item = Schema.Struct({ properties: Schema.Struct({ delimited: nested }) })
    const catalog = Schema.decodeUnknownSync(
      Schema.Struct({
        actions: Schema.Struct({ create: Schema.Struct({ input: item }), download: Schema.Struct({ input: item }) }),
      }),
    )((await new Browser(origin).get('/v1/description')).json)
    const tools = Schema.decodeUnknownSync(
      Schema.Struct({
        result: Schema.Struct({
          tools: Schema.Array(Schema.Struct({ name: Schema.String, inputSchema: Schema.Unknown })),
        }),
      }),
    )((await askMcp(origin, actor.key, 'tools/list')).json).result.tools
    for (const action of ['create', 'download'] as const) {
      const schema = Schema.decodeUnknownSync(item)(tools.find((tool) => tool.name === action)?.inputSchema)
      expect(schema).toEqual(catalog.actions[action].input)
      const fields = schema.properties.delimited.properties
      check(
        action + ' settings',
        [['utf-8', 'utf-16le'], ['en-US', 'de-DE'], action === 'create' ? ['comma', 'tab'] : null],
        [fields['encoding']?.enum, fields['locale']?.enum, fields['delimiter']?.enum ?? null],
      )
    }
    const id = await sheetWith(
      boss,
      'Transfer',
      [[1.25, '0012', '=A1*2', 'Schöne Grüße', 'x,y', 'first\nsecond']],
      acme.shared,
    )
    const original = numberIn(await boss.read(id))
    const outcome = (value: unknown) => (isRefusal(value) ? value.refused : 'ok')
    const delimited = { encoding: 'utf-16le', locale: 'de-DE' } as const
    const request = { id, format: 'tsv', place: 'Sheet1', delimited } as const
    check('outsider', 'not_found', outcome(await foreign.act('download', request)))
    check('viewer', 'ok', outcome(await viewer.act('download', request)))
    check('no range', 'invalid', outcome(await who.act('download', { ...request, place: 'Sheet1!A1' })))
    check(
      'office is not worksheet text',
      'invalid',
      outcome(await who.act('download', { ...request, format: 'office' })),
    )
    const options = { ...delimited, delimiter: 'tab' } as const
    check(
      'no empty template',
      'invalid',
      outcome(
        await who.act('create', {
          type: 'spreadsheet',
          title: 'New sheet',
          in: acme.shared,
          changeId: actor.changeId(),
          delimited: options,
        }),
      ),
    )
    check(
      'no workbook copy',
      'invalid',
      outcome(
        await who.act('create', {
          type: 'spreadsheet',
          title: 'Copy',
          in: acme.shared,
          from: id,
          changeId: actor.changeId(),
          delimited: options,
        }),
      ),
    )
    for (const format of ['csv', 'tsv'] as const) {
      const url = idIn(good(await who.act('download', { ...request, format })), 'url')
      const response = await fetch(url)
      const content = Buffer.from(await response.arrayBuffer())
      check(
        format + ' encoding',
        (format === 'csv' ? 'text/csv' : 'text/tab-separated-values') + '; charset=utf-16le',
        response.headers.get('content-type'),
      )
      check(
        format + ' values',
        '\uFEFF' +
          ['"1,25"', '0012', '"2,5"', 'Schöne Grüße', '"x,y"', '"first\nsecond"'].join(format === 'csv' ? ',' : '\t') +
          '\r\n',
        content.toString('utf16le'),
      )
      const upload = good(
        await who.act('upload', { name: 'Amounts.' + format, size: content.length, changeId: actor.changeId() }),
      )
      const sent = await fetch(idIn(upload, 'url'), {
        method: 'PUT',
        headers: { 'content-type': 'application/octet-stream' },
        body: new Uint8Array(content),
      })
      expect(sent.status).toBe(200)
      const from = upload.uploadId
      const ask = {
        type: 'spreadsheet',
        title: 'Received ' + format,
        from,
        changeId: actor.changeId(),
        delimited: { ...delimited, delimiter: format === 'csv' ? 'comma' : 'tab' },
      } as const
      check(
        format + ' mismatched encoding',
        'invalid',
        outcome(
          await who.act('create', {
            ...ask,
            changeId: actor.changeId(),
            delimited: { ...ask.delimited, encoding: 'utf-8' },
          }),
        ),
      )
      const prepared = good(who.prepare('create', ask))
      const made = good(await prepared.send()),
        again = good(await prepared.send())
      const copied = idIn(made)
      check(format + ' one creation on retry', [true, true], [again.id === copied, again.change === made.change])
      const row = good(await who.act('fetch', { id: copied, what: 'content', place: 'Sheet1!A1:F1' })).cells?.[0]
      check(
        format + ' imported types',
        [1.25, '0012', 2.5, 'Schöne Grüße', 'x,y', 'first\nsecond'],
        row?.map((cell) => cell.value),
      )
      check(
        format + ' no imported formulas',
        false,
        row?.some((cell) => cell.formula !== undefined),
      )
      check(
        format + ' changes stay private',
        'not_found',
        outcome(await viewer.act('fetch', { id: copied, what: 'content' })),
      )
    }
    check('unchanged original', original, numberIn(await boss.read(id)))
    process.stdout.write('TEXT_SETTINGS ' + JSON.stringify(rows) + '\n')
    return rows.map((r) => r.actual)
  } finally {
    await files.close()
  }
}
it('T14 F11 round-trips configured text formats and checks tenant isolation with the installed SDK [cap:SH-76]', async () => {
  expect(await withInstalledClient(async (connect) => inspect('sdk', () => connect))).toHaveLength(23)
}, 120000)
it('T14 F11 compares explicit encodings, discovery and number locales through HTTP and MCP [cap:SH-76]', async () => {
  const http = await inspect(
    'http',
    (origin) => (who) => actionClient((name, body) => overHttp(who, origin).caller.send(name, body)),
  )
  const mcp = await inspect(
    'mcp',
    (origin) => (who) => actionClient((name, body) => overMcp(who, origin).send(name, body)),
  )
  expect(mcp).toEqual(http)
}, 120000)
