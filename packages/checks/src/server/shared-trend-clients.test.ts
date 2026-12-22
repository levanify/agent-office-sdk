import { actionClient, isRefusal, type OfficeActionClient } from '@office/core'
import { OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { given, openFiles, sheetWith, type Files } from './changed-in-office.ts'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, good, idIn, joins, type Caller } from './test-office.ts'

type Connect = (who: Caller) => OfficeActionClient
const reason = (answer: unknown) => (isRefusal(answer) ? answer.refused : undefined)
const trend = {
  edit: 'setSparkline',
  kind: 'column',
  empty: 'gap',
  axis: true,
  shared: true,
  colour: '#166644',
} as const
async function compare(files: Files, writer: Caller, viewer: Caller, outsider: Caller, make: Connect) {
  const { boss, acme } = files
  const id = await sheetWith(
    boss,
    'Regions',
    [
      [1, null, 3],
      [7, 9, 13],
      [14, 2, 3],
      [8, 3, 4],
      [30, 50, 95],
    ],
    acme.shared,
  )
  const api = make(writer),
    readOnly = make(viewer),
    other = make(outsider)
  const detail = { id, what: 'capabilities', place: 'spreadsheet.setSparkline' } as const
  const described = good(await api.act('fetch', detail)).operations?.[0]
  expect(described?.permission).toBe('allowed')
  expect(described?.schema).toHaveProperty('properties.shared')
  expect(good(await readOnly.act('fetch', detail)).operations?.[0]?.permission).toBe('denied')
  expect(reason(await other.act('fetch', detail))).toBe('not_found')
  const ask = { id, what: 'object', place: 'Sheet1!D2' } as const
  const read = async () => good(await api.act('fetch', ask))
  const initial = await read()
  const basis = (person: Caller, state: typeof initial) => ({
    id,
    baseRevision: state.revision,
    request: state.request,
    seen: [state.seen],
    changeId: person.changeId(),
    exactRevision: true,
  })
  const ranged = (target: string, source: string) => ({
    ...trend,
    target: 'Sheet1!' + target,
    source: 'Sheet1!' + source,
  })
  const groups = [ranged('D1:D2', 'A1:C2'), ranged('D3:D4', 'A3:C4')]
  const limited = good(await readOnly.act('fetch', ask))
  expect(reason(await readOnly.act('edit', { ...basis(viewer, limited), edits: groups }))).toBe('not_allowed')
  expect(reason(await other.act('fetch', ask))).toBe('not_found')
  const create = good(api.prepare('edit', { ...basis(writer, initial), edits: groups }))
  const created = good(await create.send())
  expect(good(await create.send()).change).toBe(created.change)
  const xml = async () => {
    const sheet = OfficePackage.open(await given(boss, id)).text('xl/worksheets/sheet1.xml') ?? ''
    return Array.from(sheet.matchAll(/<x14:sparklineGroup\b[^>]*>([\s\S]*?)<\/x14:sparklineGroup>/g), ([, body]) =>
      Array.from((body ?? '').matchAll(/<xm:sqref>(D\d)<\/xm:sqref>/g), ([, at]) => at).sort((a, b) =>
        String(a).localeCompare(String(b)),
      ),
    ).sort((a, b) => String(a[0]).localeCompare(String(b[0])))
  }
  const original = [
    ['D1', 'D2'],
    ['D3', 'D4'],
  ]
  expect(await xml()).toEqual(original)
  const prior = await read()
  expect(prior.objects?.[0]?.cell?.sparkline).toMatchObject({ shared: true, kind: 'column', source: 'Sheet1!A2:C2' })
  expect(reason(await api.act('edit', { ...basis(writer, prior), edits: [ranged('D2', 'A1:C3')] }))).toBe('invalid')
  await boss.edit(id, [{ edit: 'setCells', at: 'Sheet1!C5', values: [[120]] }])
  const rebind = ranged('D2', 'A5:C5')
  expect(reason(await api.act('edit', { ...basis(writer, prior), edits: [rebind] }))).toBe('changed_since')
  const current = await read()
  expect(current.revision).toBe(prior.revision + 1)
  const change = good(api.prepare('edit', { ...basis(writer, current), edits: [rebind] }))
  const saved = good(await change.send())
  expect(good(await change.send()).change).toBe(saved.change)
  const observed = await read()
  expect(observed.revision).toBe(current.revision + 1)
  expect(observed.objects?.[0]?.cell?.sparkline).toMatchObject({ shared: true, source: 'Sheet1!A5:C5' })
  expect(await xml()).toEqual(original)
  const split = good(await api.act('edit', { ...basis(writer, observed), edits: [ranged('D2:D3', 'A1:C2')] }))
  expect(await xml()).toEqual([['D1'], ['D2', 'D3'], ['D4']])
  good(await api.act('undo', { of: [idIn(split, 'change')], changeId: writer.changeId() }))
  expect(await xml()).toEqual(original)
  const removal = good(
    await api.act('edit', {
      ...basis(writer, await read()),
      edits: [{ edit: 'setSparkline', target: 'Sheet1!D2', source: null }],
    }),
  )
  expect((await read()).objects?.[0]?.cell?.sparkline).toBeUndefined()
  good(await api.act('undo', { of: [idIn(removal, 'change')], changeId: writer.changeId() }))
  expect(await xml()).toEqual(original)
  return (await read()).objects?.[0]?.cell?.sparkline
}
it('S28 T13 T16 compares independent inline scale groups, denied updates and exact retries in an installed client, HTTP and MCP [cap:SH-59] [cap:CMD-SPREADSHEET-SET-SPARKLINE]', async () => {
  const files = await openFiles()
  try {
    const { office, acme, origin, mia } = files
    const writer = await agentOf(mia),
      viewer = await agentOf(await joins(office, acme, 'reader', 'viewer')),
      outsider = await agentOf((await company(office, 'elsewhere')).boss)
    const using = (make: Connect) => compare(files, writer, viewer, outsider, make)
    const sdk = await withInstalledClient(using)
    expect(sdk).toMatchObject({ kind: 'column', source: 'Sheet1!A5:C5', shared: true })
    const http = await using((who) => actionClient((name, body) => overHttp(who, origin).caller.send(name, body)))
    const mcp = await using((who) => actionClient((name, body) => overMcp(who, origin).send(name, body)))
    expect(http).toEqual(sdk)
    expect(mcp).toEqual(sdk)
  } finally {
    await files.close()
  }
}, 120000)
