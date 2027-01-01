import { actionClient, isRefusal, type OfficeActionClient } from '@office/core'
import type { WorkbookEdit } from '@office/sheet'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { cellsIn, openFiles, sheetWith } from './changed-in-office.ts'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, good, idIn, joins, type Caller } from './test-office.ts'

type Connect = (agent: Caller, origin: string) => OfficeActionClient
interface Observation {
  readonly surface: string
  readonly operation: string
  readonly expected: unknown
  readonly actual: unknown
}
const rules = 'Sheet1!@rules'
const detail = Schema.Record(Schema.String, Schema.Unknown)
const outcome = (result: unknown): string => (isRefusal(result) ? result.refused : 'accepted')

async function compare(surface: 'sdk' | 'http' | 'mcp', connect: Connect) {
  const files = await openFiles()
  try {
    const { boss, mia, origin, office, acme } = files
    const me = await agentOf(mia),
      client = connect(me, origin)
    const id = await sheetWith(
      boss,
      'Checked orders',
      [
        ['Limit', 'Units', 'Region', 'Paid', 'Total paid', 'Left'],
        [10, 4, 'North', 2.5, '=SUM(D2:D4)', '=A2-B2'],
        [20, 5, 'South', 0, null, '=A3-B3'],
      ],
      acme.shared,
    )
    await boss.edit(id, [
      { edit: 'addSheet', name: 'Lists' },
      { edit: 'setCells', at: 'Lists!A1', values: [['North'], ['South']] },
    ])
    const observations: Observation[] = []
    const record = (operation: string, expected: unknown, actual: unknown) => {
      expect(actual, operation).toEqual(expected)
      observations.push({ surface, operation, expected, actual })
    }
    const revision = async () => good(await client.act('fetch', { id, what: 'outline' })).revision
    const send = async (edits: readonly WorkbookEdit[], as = client, who = me, changeId = who.changeId()) => {
      const read = good(await as.act('fetch', { id, what: 'outline' }))
      return as.act('edit', {
        id,
        baseRevision: read.revision,
        request: read.request,
        seen: [read.seen],
        changeId,
        edits: [...edits],
      })
    }
    const inspect = async (cell: string, as = client) => {
      const found = good(await as.act('fetch', { id, what: 'object', place: rules + ':' + cell })).objects ?? []
      return Schema.decodeUnknownSync(detail)(JSON.parse(found[0]?.text ?? '{}'))
    }
    const totals = () => cellsIn(boss, id, 'Sheet1!E2:F3')

    const described = good(await client.act('fetch', { id, what: 'capabilities', place: 'spreadsheet.setInputRule' }))
    record('discover the rule addresses', true, described.operations?.[0]?.does.includes('Sheet1!@rules:B2') ?? false)
    good(
      await send([
        {
          edit: 'setInputRule',
          range: 'Sheet1!B2:B9',
          rule: { allow: 'number', is: 'between', value: 1, and: '=A2' },
          help: { title: 'Units', text: 'Within the limit' },
          whenWrong: { do: 'stop', text: 'Above the limit' },
        },
        { edit: 'setInputRule', range: 'Sheet1!C2:C9', rule: { allow: 'list', from: 'Lists!A1:A2' } },
        { edit: 'setInputRule', range: 'Sheet1!D2:D9', rule: { allow: 'checkbox', checked: 2.5, unchecked: 0 } },
      ]),
    )
    const listing = good(await client.act('fetch', { id, what: 'object', place: rules }))
    record(
      'list numbered rules',
      [
        ['inputRule', 1, 'number', ['Sheet1!B2:B9']],
        ['inputRule', 2, 'list', ['Sheet1!C2:C9']],
        ['inputRule', 3, 'checkbox', ['Sheet1!D2:D9']],
      ],
      listing.objects?.map(({ kind, text }) => {
        const { number, allow, areas } = Schema.decodeUnknownSync(detail)(JSON.parse(text ?? '{}'))
        return [kind, number, allow, areas]
      }),
    )
    const units = await inspect('B3')
    record(
      'bounds, prompt and message in effect',
      [[1, 20], 'fits', 'Within the limit', 'Above the limit'],
      [
        units['bounds'],
        units['state'],
        Schema.decodeUnknownSync(detail)(units['help'])['text'],
        Schema.decodeUnknownSync(detail)(units['whenWrong'])['text'],
      ],
    )
    record('choices from the other sheet', ['North', 'South'], (await inspect('C2'))['choices'])
    const box = async (as = client) =>
      good(await as.act('fetch', { id, what: 'content', place: 'Sheet1!D2:D4' })).cells?.map(
        (line) => line[0]?.checkbox,
      )
    const pair = { checked: 2.5, unchecked: 0 }
    const boxes = [
      { ...pair, on: true, state: 'checked' },
      { ...pair, on: false, state: 'unchecked' },
      { ...pair, on: false, state: 'blank' },
    ]
    record('typed checkbox states', boxes, await box())

    const before = await revision()
    type Line = readonly [number, number, string]
    const paste = (first: Line, second: Line) =>
      ({
        edit: 'setCells',
        at: 'Sheet1!A2',
        validate: true,
        values: [[...first], [...second]],
      }) satisfies WorkbookEdit
    const source = { edit: 'setCells', at: 'Lists!A2', values: [['East']] } satisfies WorkbookEdit
    const wrong = [
      source,
      { edit: 'setCells', at: 'Sheet1!E3', values: [['=SUM(B2:B9)']] },
      paste([3, 4, 'North'], [9, 5, 'South']),
    ] satisfies readonly WorkbookEdit[]
    const changeId = me.changeId()
    const refused = await send(wrong, client, me, changeId)
    record(
      'refuse the whole batch',
      ['invalid', true, true, false],
      [
        outcome(refused),
        isRefusal(refused) && refused.message.includes('Sheet1!B2'),
        isRefusal(refused) && refused.message.includes('Sheet1!C3'),
        isRefusal(refused) && refused.message.includes('Sheet1!B3'),
      ],
    )
    record('retry of a refused change stays refused', 'invalid', outcome(await send(wrong, client, me, changeId)))
    record(
      'no revision, value or calculation moved',
      [
        before,
        [
          [2.5, 6],
          [null, 15],
        ],
        ['South'],
      ],
      [await revision(), await totals(), (await cellsIn(boss, id, 'Lists!A2'))[0]],
    )
    record(
      'text that looks like the number',
      'invalid',
      outcome(
        await send([{ edit: 'setCells', at: 'Sheet1!D3', validate: true, values: [[{ kind: 'text', text: '2.5' }]] }]),
      ),
    )

    const latest = good(await client.act('fetch', { id, what: 'outline' }))
    const pending = good(
      client.prepare('edit', {
        id,
        baseRevision: latest.revision,
        request: latest.request,
        seen: [latest.seen],
        changeId: me.changeId(),
        edits: [
          source,
          paste([5, 4, 'North'], [9, 5, 'East']),
          { edit: 'setCells', at: 'Sheet1!D3', validate: true, values: [[2.5]] },
        ],
      }),
    )
    const accepted = good(await pending.send())
    const again = good(await pending.send())
    record(
      'commit the corrected batch once',
      [
        before + 1,
        before + 1,
        true,
        [
          [5, 1],
          [null, 4],
        ],
      ],
      [accepted.revision, again.revision, idIn(again, 'change') === idIn(accepted, 'change'), await totals()],
    )
    good(await client.act('undo', { of: [idIn(accepted, 'change')], changeId: me.changeId() }))
    record(
      'undo restores sources and totals',
      [
        [
          [2.5, 6],
          [null, 15],
        ],
        ['North', 'South'],
      ],
      [await totals(), (await inspect('C2'))['choices']],
    )

    for (const role of ['viewer', 'commenter']) {
      const limited = await agentOf(await joins(office, acme, role, role)),
        reader = connect(limited, origin)
      record(
        role + ' cannot inspect rules',
        'not_allowed',
        outcome(await reader.act('fetch', { id, what: 'object', place: rules })),
      )
      record(
        role + ' cannot inspect one cell',
        'not_allowed',
        outcome(await reader.act('fetch', { id, what: 'object', place: rules + ':C2' })),
      )
      record(role + ' still sees checkbox states', boxes, await box(reader))
      record(
        role + ' cannot change a rule',
        'not_allowed',
        outcome(await send([{ edit: 'setInputRule', range: 'Sheet1!B2:B9', rule: null }], reader, limited)),
      )
    }
    const reading = connect(await agentOf(mia, true), origin)
    record('a read-only editor connection can inspect', ['North', 'South'], (await inspect('C2', reading))['choices'])
    const outsider = connect(await agentOf((await company(office, 'other')).boss), origin)
    record(
      'another organisation cannot find it',
      'not_found',
      outcome(await outsider.act('fetch', { id, what: 'object', place: rules })),
    )
    const read = good(await client.act('fetch', { id, what: 'outline' }))
    await boss.edit(id, [{ edit: 'setCells', at: 'Lists!A1', values: [['West']] }])
    const stale = { id, baseRevision: read.revision, request: read.request, seen: [read.seen], exactRevision: true }
    record(
      'an exact stale toggle',
      'changed_since',
      outcome(
        await client.act('edit', {
          ...stale,
          changeId: me.changeId(),
          edits: [{ edit: 'setCells', at: 'Sheet1!D2', validate: true, values: [[0]] }],
        }),
      ),
    )
    record(
      'a choice that a colleague removed',
      'invalid',
      outcome(await send([{ edit: 'setCells', at: 'Sheet1!C2', validate: true, values: [['North']] }])),
    )
    await boss.edit(id, [{ edit: 'protectSheet', sheet: 'Sheet1', on: true, editable: 'Sheet1!B2:D9' }])
    record(
      'protection still guards the rules',
      'not_allowed',
      outcome(await send([{ edit: 'setInputRule', only: { sheet: 'Sheet1', rule: 1 }, rule: null }])),
    )
    record(
      'protection keeps rules readable',
      3,
      good(await client.act('fetch', { id, what: 'object', place: rules })).objects?.length,
    )
    process.stdout.write('INPUT_RULES ' + JSON.stringify(observations) + '\n')
    return observations.map(({ operation, actual }) => ({ operation, actual }))
  } finally {
    await files.close()
  }
}
it('S25 T13 inspects rules, checks typed values and rolls back a refused batch through the installed client [cap:SH-24] [cap:SH-25] [cap:CMD-SPREADSHEET-SET-INPUT-RULE]', async () => {
  await withInstalledClient(async (connect) => {
    expect(await compare('sdk', connect)).not.toHaveLength(0)
  })
}, 120_000)
it('S25 T13 inspects rules, checks typed values and rolls back a refused batch over HTTP and MCP [cap:SH-24] [cap:SH-25] [cap:CMD-SPREADSHEET-SET-INPUT-RULE]', async () => {
  const http = await compare('http', (who, origin) =>
    actionClient((name, body) => overHttp(who, origin).caller.send(name, body)),
  )
  const mcp = await compare('mcp', (who, origin) => actionClient((name, body) => overMcp(who, origin).send(name, body)))
  expect(http).toEqual(mcp)
}, 120_000)
