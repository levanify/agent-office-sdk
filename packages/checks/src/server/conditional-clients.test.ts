import { byDefault, actionClient, isRefusal, type OfficeActionClient } from '@office/core'
import { joinedTypes } from '@office/server'
import { type WorkbookEdit } from '@office/sheet'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { sheetWith } from './changed-in-office.ts'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, good, idIn, joins, makePlace, openOffice, type Caller } from './test-office.ts'

type Connect = (who: Caller) => OfficeActionClient
type Observation = {
  readonly operation: string
  readonly expected: unknown
  readonly actual: unknown
  readonly surface: string
}
const formats = 'Sheet1!@formats'
const colour = { when: 'value', is: 'greaterThan', value: 0, look: { fill: '#7722AA' }, stop: true } as const
const override = { when: 'formula', formula: '=B2>$A2', look: { fill: '#11AA44', bold: true } } as const
const selection = {
  edit: 'setConditionalFormats',
  range: 'Sheet1!B2:B4',
  rules: [colour, override],
} satisfies WorkbookEdit
const clear = { ...selection, rules: null } satisfies WorkbookEdit
const move = { edit: 'setConditionalFormats', only: { sheet: 'Sheet1', rule: 2 }, place: 1 } satisfies WorkbookEdit
const effect = Schema.Struct({
  fill: Schema.NullOr(Schema.String),
  bold: Schema.Boolean,
  matched: Schema.Array(Schema.String),
  icon: Schema.optional(Schema.Struct({ colour: Schema.String })),
  bar: Schema.optional(Schema.Struct({ axis: Schema.optional(Schema.Finite), from: Schema.Finite, to: Schema.Finite })),
  valueHidden: Schema.Boolean,
})
const definition = Schema.Struct({
  areas: Schema.Array(Schema.String),
  priority: Schema.Finite,
  stop: Schema.Boolean,
  kind: Schema.String,
  formulas: Schema.Array(Schema.String),
})
const values = [
  ['Minimum', 'Sales', 'Bar', 'Flag', 'Scale'],
  [1, 4, -8, -8, -8],
  [12, 7, 0, 0, 0],
  [5, 10, 24, 24, 24],
]
const visual: WorkbookEdit[] = [
  {
    edit: 'setConditionalFormats',
    range: 'Sheet1!C2:C4',
    rules: [{ when: 'bar', colour: '#1111FF', valueShown: false }],
  },
  {
    edit: 'setConditionalFormats',
    range: 'Sheet1!D2:D4',
    rules: [{ when: 'icons', icons: '3Flags', from: ['min', { at: 'num', value: 0 }, { at: 'num', value: 24 }] }],
  },
  {
    edit: 'setConditionalFormats',
    range: 'Sheet1!E2:E4',
    rules: [
      {
        when: 'colourScale',
        stops: [
          { at: 'min', colour: '#221133' },
          { at: 'max', colour: '#1199CC' },
        ],
      },
    ],
  },
]
async function compare(surface: 'sdk' | 'http' | 'mcp', connect: (origin: string) => Connect) {
  const types = await joinedTypes(new URL('../../../draw/fonts/', import.meta.url))
  const place = await makePlace()
  let office = openOffice(place, { types })
  try {
    const { port } = await office.listen({ port: 0 })
    const origin = 'http://127.0.0.1:' + port
    const client = connect(origin)
    const team = await company(office, 'acme')
    const editor = await joins(office, team, 'clara', 'editor')
    const writer = await agentOf(editor)
    const sdk = client(writer)
    const id = await sheetWith(team.boss, 'Conditional', values, team.shared)
    await team.boss.edit(id, [{ edit: 'setTable', name: 'Orders', range: 'Sheet1!A1:E4' }, ...visual])
    const observations: Observation[] = []
    const record = (operation: string, expected: unknown, actual: unknown) => {
      expect(actual, operation).toEqual(expected)
      observations.push({ surface, operation, expected, actual })
    }
    const refusal = (operation: string, expected: string, result: unknown) => {
      if (!isRefusal(result)) throw Error(operation + ' was accepted')
      record(operation, expected, result.refused)
    }
    const detail = { id, what: 'capabilities', place: 'spreadsheet.setConditionalFormats' } as const
    const ask = { id, what: 'outline' } as const
    const discover = good(await sdk.act('fetch', detail))
    const command = discover.operations?.[0]
    if (command === undefined || discover.operations?.length !== 1) throw Error('Expected conditional formats')
    const schema = Schema.decodeUnknownSync(
      Schema.Struct({
        required: byDefault(Schema.Array(Schema.String), []),
        properties: Schema.Record(Schema.String, Schema.Unknown),
      }),
    )(command.schema)
    const axes = ['range', 'rules', 'keepOthers', 'only', 'place']
    record(
      'discover ordered and individual rules',
      ['spreadsheet.setConditionalFormats', 'edit', 1, 'editor', 'allowed', [], axes],
      [
        command.id,
        command.action,
        command.version,
        command.role,
        command.permission,
        schema.required,
        axes.filter((key) => key in schema.properties),
      ],
    )
    record('discover both format addresses', true, command.does.includes('Sheet1!@formats:B2'))
    const before = good(await sdk.act('fetch', ask))
    const basis = (changeId: string, read: typeof before) => ({
      id,
      baseRevision: read.revision,
      request: read.request,
      seen: [read.seen],
      changeId,
    })
    const pending = good(sdk.prepare('edit', { ...basis(writer.changeId(), before), edits: [selection] }))
    const first = good(await pending.send())
    const retry = good(await pending.send())
    record(
      'acknowledge once on retry',
      [2, 3, 3, true],
      [before.revision, first.revision, retry.revision, retry.change === idIn(first, 'change')],
    )
    await office.close()
    office = openOffice(place, { origin, types })
    await office.listen({ port })
    const back = await agentOf(editor.on(office))
    const connected = client(back)

    const objects = async (client: OfficeActionClient, place: string) =>
      good(await client.act('fetch', { id, what: 'object', place })).objects ?? []
    const cell = async (address: string, reader = connected) =>
      Schema.decodeUnknownSync(effect)(JSON.parse((await objects(reader, formats + ':' + address))[0]?.text ?? '{}'))
    const rules = async () =>
      (await objects(connected, formats)).map((item) => ({
        id: item.id,
        ...Schema.decodeUnknownSync(definition)(JSON.parse(item.text ?? '{}')),
      }))
    const original = await rules()
    const priority = original[0]?.id,
      formula = original[1]?.id
    record(
      'restart restores rule order',
      ['cellIs', 'expression', 'colorScale', 'iconSet', 'dataBar'],
      original.map((rule) => rule.kind),
    )
    record('read relative formula', ['B2>$A2'], original[1]?.formulas)
    const inspect = async (operation: string, first: boolean) => {
      const read = await cell('B2')
      record(operation, first ? ['#7722AA', false, true] : ['#11AA44', true, true], [
        read.fill,
        read.bold,
        JSON.stringify(read.matched) === JSON.stringify(first ? [priority] : [formula, priority]),
      ])
    }
    await inspect('stop excludes later formulas', true)
    const bar = await cell('C2')
    record(
      'negative bar crosses no axis',
      [0, 0.25, 0.25, true],
      [bar.bar?.from, bar.bar?.to, bar.bar?.axis, bar.valueHidden],
    )
    record(
      'icon threshold ties',
      ['#D65532', '#EDB845', '#68A490'],
      [(await cell('D2')).icon?.colour, (await cell('D3')).icon?.colour, (await cell('D4')).icon?.colour],
    )
    record('gradient ends', ['#221133', '#1199CC'], [(await cell('E2')).fill, (await cell('E4')).fill])
    const page = good(await connected.act('fetch', { id, what: 'object', place: formats, limit: 2 }))
    const next = good(
      await connected.act('fetch', { id, what: 'object', place: formats, limit: 2, after: page.next ?? '' }),
    )
    record(
      'continue in rule order',
      [2, 2, true],
      [page.objects?.length, next.objects?.length, next.objects?.[0]?.id === original[2]?.id],
    )
    for (const role of ['viewer', 'commenter']) {
      const restricted = await agentOf(await joins(office, { ...team, boss: team.boss.on(office) }, role, role))
      const limited = client(restricted)
      const capabilities = good(await limited.act('fetch', detail))
      const read = good(await limited.act('fetch', ask))
      record(role + ' sees effective fill', '#7722AA', (await cell('B2', limited)).fill)
      record(role + ' write permission', 'denied', capabilities.operations?.[0]?.permission)
      refusal(
        role + ' clear',
        'not_allowed',
        await limited.act('edit', {
          ...basis(restricted.changeId(), read),
          edits: [clear],
        }),
      )
    }
    const outsider = client(await agentOf((await company(office, 'other')).boss))
    refusal(
      'other organization rules',
      'not_found',
      await outsider.act('fetch', { id, what: 'object', place: formats }),
    )
    refusal('other organization discovery', 'not_found', await outsider.act('fetch', detail))
    const send = async (edits: readonly WorkbookEdit[]) => {
      const read = good(await connected.act('fetch', ask))
      return connected.act('edit', { ...basis(back.changeId(), read), edits: [...edits] })
    }

    refusal(
      'invalid address',
      'invalid',
      await connected.act('fetch', { id, what: 'object', place: formats + ':A1:B4' }),
    )
    refusal('malformed edit', 'invalid', await send([{ ...move, only: { sheet: 'Sheet1', rule: 77 } }]))
    refusal('batch rollback', 'invalid', await send([move, { ...move, range: 'Sheet1!A1', rules: [colour, override] }]))
    await inspect('failed batch preserves identities', true)
    const stale = good(await connected.act('fetch', ask))
    await team.boss.on(office).edit(id, [{ edit: 'setCells', at: 'Sheet1!Z1', values: [[19]] }])
    refusal(
      'stale exact clear',
      'changed_since',
      await connected.act('edit', { ...basis(back.changeId(), stale), edits: [clear], exactRevision: true }),
    )
    const release = good(await send([move]))
    await inspect('reorder changes relative style', false)
    const undo = good(await connected.act('undo', { of: [idIn(release, 'change')], changeId: back.changeId() }))
    await inspect('undo order', true)
    good(await connected.act('undo', { of: [idIn(undo, 'change')], changeId: back.changeId() }))
    await inspect('redo order', false)
    good(await send([{ edit: 'setCells', at: 'Sheet1!A5', values: [[3, 8, -4, 4, 12]] }]))
    const grown = await rules()
    record(
      'extend complete body rows',
      ['Sheet1!B2:B5', '#11AA44', true],
      [grown[0]?.areas[0], (await cell('B5')).fill, formula === grown[0]?.id],
    )
    good(await send([{ edit: 'setCells', at: 'Sheet1!A5', values: [[9]] }]))
    record('indirect reference refresh', '#7722AA', (await cell('B5')).fill)
    good(await send([{ edit: 'protectSheet', sheet: 'Sheet1', on: true, editable: 'Sheet1!B2:B4' }]))
    refusal('unlocked content is not permission to change rules', 'not_allowed', await send([clear]))
    await inspect('protected format persists', false)
    const peer = good(await connected.act('fetch', { id, what: 'content', place: 'Sheet1!Z1' }))
    record('peer cell survives undo and growth', 19, peer.cells?.[0]?.[0]?.value)
    process.stdout.write('CONDITIONAL_OBSERVATIONS ' + JSON.stringify(observations) + '\n')
    return observations.map((row) => row.actual)
  } finally {
    await office.close()
    await place.drop()
  }
}
it('S14 T13 compares the order and effects of conditional formats through the installed client [cap:SH-16] [cap:SH-17] [cap:SH-18] [cap:CMD-SPREADSHEET-SET-CONDITIONAL-FORMATS]', async () => {
  await withInstalledClient(async (connect) => {
    expect(await compare('sdk', () => connect)).toHaveLength(31)
  })
}, 120_000)
it('S14 T16 compares conditional formatting, growth, rollback and indicators over HTTP and MCP [cap:SH-16] [cap:SH-17] [cap:SH-18] [cap:CMD-SPREADSHEET-SET-CONDITIONAL-FORMATS]', async () => {
  const http = await compare(
    'http',
    (origin) => (who) => actionClient((name, body) => overHttp(who, origin).caller.send(name, body)),
  )
  const mcp = await compare(
    'mcp',
    (origin) => (who) => actionClient((name, body) => overMcp(who, origin).send(name, body)),
  )
  expect(http).toEqual(mcp)
}, 120_000)
