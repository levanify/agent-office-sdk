import { actionClient, isRefusal, type OfficeActionClient } from '@office/core'
import { expect, it } from 'vitest'
import { seriesPoints } from '../charts/points-of-series.ts'
import { chartInFile } from '../charts/uploaded-chart.ts'
import { given, openFiles, type Files } from './changed-in-office.ts'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, good, idIn, joins, type Caller } from './test-office.ts'

type Connect = (who: Caller) => OfficeActionClient
type Host = 'spreadsheet' | 'deck'
const refused = (answer: unknown) => (isRefusal(answer) ? answer.refused : undefined)
const data = {
  labels: [3, 7, 11],
  series: [
    { name: 'Sales', values: [10, 20, 30] },
    { name: 'Costs', values: [5, 8, 18] },
  ],
}
async function compare(files: Files, type: Host, writer: Caller, viewer: Caller, outsider: Caller, make: Connect) {
  const { boss, acme } = files
  const id = idIn(await boss.do('create', { type, title: 'Margin', in: acme.shared }))
  const chart = type === 'deck' ? 'Slide 1/Margin' : 'Sheet1!Chart 1'
  const on = type === 'deck' ? 'Slide 1' : 'Sheet1!E2'
  const client = make(writer)
  const limited = make(viewer)
  const other = make(outsider)
  const detail = { id, what: 'capabilities', place: type + '.setSeries' } as const
  const command = good(await client.act('fetch', detail)).operations?.[0]
  expect(command?.id).toBe(type + '.setSeries')
  expect(command?.permission).toBe('allowed')
  expect(JSON.stringify(command?.schema)).toContain('scatter')
  expect(good(await limited.act('fetch', detail)).operations?.[0]?.permission).toBe('denied')
  expect(refused(await other.act('fetch', detail))).toBe('not_found')
  const look = { id, what: 'outline', place: chart } as const
  if (type === 'deck') await boss.edit(id, [{ edit: 'addSlide', layout: 'Blank', where: 'end' }])
  await boss.edit(id, [{ edit: 'addChart', on, ...(type === 'deck' ? { name: 'Margin' } : {}), kind: 'column', data }])
  const read = async () => good(await client.act('fetch', look))
  const start = await read()
  const basis = (person: Caller, snapshot: typeof start) => ({
    id,
    baseRevision: snapshot.revision,
    request: snapshot.request,
    seen: [snapshot.seen],
    changeId: person.changeId(),
    exactRevision: true,
  })
  const anchor = start.outline?.[0]?.id
  expect(anchor).toBeDefined()
  expect(start.outline?.[0]?.title).toContain('column')
  const edit = { edit: 'setSeries', chart, series: 'all', kind: 'scatter' }
  const access = good(await limited.act('fetch', look))
  expect(refused(await limited.act('edit', { ...basis(viewer, access), edits: [edit] }))).toBe('not_allowed')
  expect(refused(await other.act('fetch', look))).toBe('not_found')
  expect(refused(await client.act('edit', { ...basis(writer, start), edits: [{ ...edit, kind: 'missing' }] }))).toBe(
    'invalid',
  )
  expect((await read()).revision).toBe(start.revision)
  await boss.edit(id, [
    { edit: 'setSeries', chart, series: 'Costs', points: [{ point: 2, colour: '#CA1234', label: 'Check margin' }] },
  ])
  expect(refused(await client.act('edit', { ...basis(writer, start), edits: [edit] }))).toBe('changed_since')
  const current = await read()
  const pending = good(client.prepare('edit', { ...basis(writer, current), edits: [edit] }))
  const saved = good(await pending.send())
  const change = idIn(saved, 'change')
  const replay = good(await pending.send())
  expect(replay.change).toBe(change)
  expect(replay.revision).toBe(current.revision + 1)
  const verify = async (kind: 'column' | 'scatter', offset: number) => {
    const info = await read()
    expect(info.revision).toBe(current.revision + offset)
    expect(info.outline?.[0]?.id).toBe(anchor)
    expect(info.outline?.[0]?.title).toContain(kind)
    const bytes = await given(boss, id)
    const file = type === 'deck' ? chartInFile.deck(bytes, chart) : chartInFile.sheet(bytes, chart)
    const result = file.chart()
    expect(result.spec.plot.kind).toBe(kind === 'column' ? 'axes' : 'dots')
    expect(seriesPoints(result, 'Costs')).toEqual(['1 colour label'])
    expect(seriesPoints(result, 'Sales')).toEqual([])
    return file.says().rows
  }
  const points = await verify('scatter', 1)
  const back = good(await client.act('undo', { of: [change], changeId: writer.changeId() }))
  const columns = await verify('column', 2)
  good(await client.act('undo', { of: [idIn(back, 'change')], changeId: writer.changeId() }))
  expect(await verify('scatter', 3)).toEqual(points)
  return { points, columns }
}
async function parity(type: Host) {
  const files = await openFiles()
  try {
    const { office, acme, origin, mia } = files
    const writer = await agentOf(mia),
      viewer = await agentOf(await joins(office, acme, 'reader', 'viewer')),
      outsider = await agentOf((await company(office, 'elsewhere')).boss)
    const using = (make: Connect) => compare(files, type, writer, viewer, outsider, make)
    const sdk = await withInstalledClient(using)
    const http = await using((who) => actionClient((name, body) => overHttp(who, origin).caller.send(name, body)))
    const mcp = await using((who) => actionClient((name, body) => overMcp(who, origin).send(name, body)))
    expect(mcp).toEqual(sdk)
    expect(http).toEqual(sdk)
    return sdk.columns
  } finally {
    await files.close()
  }
}
const expected = [
  ['3', '10', '5'],
  ['7', '20', '8'],
  ['11', '30', '18'],
]
it('H05 T13 T16 compares spreadsheet chart conversion, retry and access in the installed client, HTTP and MCP [cap:SH-55]', async () => {
  expect(await parity('spreadsheet')).toEqual(expected)
}, 120000)
it('H05 T13 T16 compares deck chart conversion, retry and access in the installed client, HTTP and MCP [cap:SL-32]', async () => {
  expect(await parity('deck')).toEqual(expected)
}, 120000)
