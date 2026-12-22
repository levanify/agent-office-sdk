import { OfficePackage } from '@office/ooxml'
import { actionClient, isRefusal, type OfficeActionClient } from '@office/core'
import { expect, it } from 'vitest'
import { given, sheetWith, openFiles, type Files } from './changed-in-office.ts'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, good, idIn, joins, type Caller } from './test-office.ts'

type Connect = (who: Caller) => OfficeActionClient
const reason = (answer: unknown) => (isRefusal(answer) ? answer.refused : undefined)

async function compare(files: Files, writer: Caller, viewer: Caller, outsider: Caller, make: Connect) {
  const { boss, acme } = files

  const id = await sheetWith(
    boss,
    'Sales',
    [
      ['Month', 'Net'],
      ['May', 16],
      ['June', 19],
    ],
    acme.shared,
  )
  await boss.edit(id, [
    { edit: 'addChart', name: 'Trend', on: 'Sheet1!E2', kind: 'line', data: { range: 'Sheet1!A1:B3' } },
  ])
  const api = make(writer),
    readOnly = make(viewer),
    other = make(outsider)
  const detail = { id, what: 'capabilities', place: 'spreadsheet.moveChartToSheet' } as const
  const described = good(await api.act('fetch', detail)).operations?.[0]
  expect(described?.permission).toBe('allowed')
  expect(JSON.stringify(described?.schema)).toContain('chart')
  expect(JSON.stringify(described?.schema)).toContain('position')

  expect(good(await readOnly.act('fetch', detail)).operations?.[0]?.permission).toBe('denied')
  expect(reason(await other.act('fetch', detail))).toBe('not_found')
  const ask = { id, what: 'outline', place: 'Sheet1!Trend' } as const
  const read = async () => good(await api.act('fetch', ask))
  const before = await read()
  const basis = (person: Caller, state: typeof before) => ({
    id,
    baseRevision: state.revision,
    request: state.request,
    seen: [state.seen],
    changeId: person.changeId(),
    exactRevision: true,
  })

  const rangeEdit = { edit: 'moveChartToSheet', chart: 'Sheet1!Trend', name: 'Dashboard', position: 1 }
  const limited = good(await readOnly.act('fetch', ask))
  expect(reason(await readOnly.act('edit', { ...basis(viewer, limited), edits: [rangeEdit] }))).toBe('not_allowed')
  expect(reason(await other.act('fetch', ask))).toBe('not_found')

  const bad = { ...rangeEdit, position: 0 }
  expect(reason(await api.act('edit', { ...basis(writer, before), edits: [bad] }))).toBe('invalid')
  expect((await read()).revision).toBe(before.revision)
  await boss.edit(id, [{ edit: 'setChartText', chart: 'Sheet1!Trend', title: 'Actual sales' }])
  expect(reason(await api.act('edit', { ...basis(writer, before), edits: [rangeEdit] }))).toBe('changed_since')
  const pending = good(api.prepare('edit', { ...basis(writer, await read()), edits: [rangeEdit] }))
  const saved = good(await pending.send())
  expect(good(await pending.send()).change).toBe(saved.change)
  const readChart = async (number: number) => {
    const read = good(await api.act('fetch', { id, what: 'outline', place: 'Dashboard!Trend' }))
    expect(read.outline?.[0]?.title).toContain('Actual sales')
    const summary = good(await api.act('fetch', { id, what: 'outline' }))
    expect(summary.outline?.some((entry) => entry.title === 'Chart tab')).toBe(true)
    const file = OfficePackage.open(await given(boss, id))
    const tabs = file.relations('xl/workbook.xml').filter((r) => r.type.endsWith('/chartsheet'))
    expect(tabs).toHaveLength(1)
    const xml = file.text(file.paths.find((p) => /^xl\/charts\/chart\d+\.xml$/.test(p)) ?? '')
    expect(xml).toContain('Sheet1')
    expect(xml).toContain('Actual sales')
    expect(xml).toContain('<c:v>' + number + '</c:v>')
    return tabs.map((t) => file.contentType(t.target))
  }
  const marks = await readChart(19)
  const back = good(await api.act('undo', { of: [idIn(saved, 'change')], changeId: writer.changeId() }))
  expect(
    OfficePackage.open(await given(boss, id))
      .relations('xl/workbook.xml')
      .some((r) => r.type.endsWith('/chartsheet')),
  ).toBe(false)
  expect(good(await api.act('fetch', { id, what: 'outline', place: 'Sheet1!Trend' })).outline?.[0]?.title).toContain(
    'Actual sales',
  )
  good(await api.act('undo', { of: [idIn(back, 'change')], changeId: writer.changeId() }))
  expect(await readChart(19)).toEqual(marks)
  await boss.edit(id, [{ edit: 'setCells', at: 'Sheet1!B3', values: [[41]] }])
  expect(await readChart(41)).toEqual(marks)
  return marks
}
it('H14 S09 T13 T16 compares chart tab discovery, role restrictions, stale moves, retries and undo via installed SDK, HTTP and MCP [cap:SH-57]', async () => {
  const files = await openFiles()
  try {
    const { office, acme, origin, mia } = files
    const writer = await agentOf(mia),
      viewer = await agentOf(await joins(office, acme, 'reader', 'viewer')),
      outsider = await agentOf((await company(office, 'elsewhere')).boss)
    const using = (make: Connect) => compare(files, writer, viewer, outsider, make)
    const sdk = await withInstalledClient(using)
    expect(sdk).toEqual(['application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml'])
    const http = await using((who) => actionClient((name, body) => overHttp(who, origin).caller.send(name, body)))
    const mcp = await using((who) => actionClient((name, body) => overMcp(who, origin).send(name, body)))
    expect(http).toEqual(sdk)
    expect(mcp).toEqual(sdk)
  } finally {
    await files.close()
  }
}, 120000)
