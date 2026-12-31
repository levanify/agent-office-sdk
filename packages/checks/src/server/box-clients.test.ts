import { doc } from '@office/doc'
import { deck } from '@office/deck'
import { sheet } from '@office/sheet'
import { OfficePackage } from '@office/ooxml'
import { chartInFile } from '../charts/uploaded-chart.ts'
import { Result } from 'effect'
import { readAs, actionClient, isRefusal, type OfficeActionClient } from '@office/core'
import { expect, it } from 'vitest'
import { given, sheetWith, openFiles, type Files } from './changed-in-office.ts'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, good, idIn, joins, type Caller } from './test-office.ts'

type Connect = (who: Caller) => OfficeActionClient
const reason = (answer: unknown) => (isRefusal(answer) ? answer.refused : undefined)

it('H14 keeps box snapshots out of otherwise valid slide and document chart commands [cap:SH-58] [cap:CMD-SPREADSHEET-ADD-CHART] [cap:CMD-DECK-ADD-CHART] [cap:CMD-DOCUMENT-ADD-CHART]', () => {
  for (const engine of [sheet, doc, deck]) {
    const schema = engine.listed('addChart')?.input,
      takes = (given: object): boolean => schema !== undefined && Result.isSuccess(readAs(schema, given))
    const standard = {
      ...(engine === doc ? { where: 'end' } : { on: engine === sheet ? 'Sheet1!D2' : 'Slide 1' }),
      kind: 'scatter',
      data: { points: [{ x: [1, 2], y: [8, 10] }] },
    }
    expect(takes(standard)).toBe(true)
    expect(takes({ ...standard, data: { series: [{ values: [1, 2, 3] }] }, snapshotBox: { median: 'exclude' } })).toBe(
      engine === sheet,
    )
  }
})
async function compare(files: Files, writer: Caller, viewer: Caller, outsider: Caller, make: Connect) {
  const { boss, acme } = files

  const id = await sheetWith(boss, 'Margins', [[1], [2], [3], [4], [5], [6], [8]], acme.shared)
  const api = make(writer),
    readOnly = make(viewer),
    other = make(outsider)
  const detail = { id, what: 'capabilities', place: 'spreadsheet.addChart' } as const
  const described = good(await api.act('fetch', detail)).operations?.[0]
  expect(described?.permission).toBe('allowed')
  expect(JSON.stringify(described?.schema)).toContain('snapshotBox')
  expect(JSON.stringify(described?.schema)).toContain('exclude')

  expect(good(await readOnly.act('fetch', detail)).operations?.[0]?.permission).toBe('denied')
  expect(reason(await other.act('fetch', detail))).toBe('not_found')
  const ask = { id, what: 'object', place: 'Sheet1!A1:A7' } as const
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

  const rangeEdit = {
    edit: 'addChart',
    name: 'Spread',
    on: 'Sheet1!D2',
    kind: 'scatter',
    snapshotBox: { median: 'include' },
    data: { series: [{ values: ask.place }] },
  }
  const limited = good(await readOnly.act('fetch', ask))
  expect(reason(await readOnly.act('edit', { ...basis(viewer, limited), edits: [rangeEdit] }))).toBe('not_allowed')
  expect(reason(await other.act('fetch', ask))).toBe('not_found')

  const bad = { ...rangeEdit, snapshotBins: 3 }
  expect(reason(await api.act('edit', { ...basis(writer, before), edits: [bad] }))).toBe('invalid')
  expect((await read()).revision).toBe(before.revision)
  await boss.edit(id, [{ edit: 'setCells', at: 'Sheet1!A7', values: [[20]] }])
  expect(reason(await api.act('edit', { ...basis(writer, before), edits: [rangeEdit] }))).toBe('changed_since')
  const pending = good(api.prepare('edit', { ...basis(writer, await read()), edits: [rangeEdit] }))
  const saved = good(await pending.send())
  expect(good(await pending.send()).change).toBe(saved.change)
  const place = 'Sheet1!Spread'
  const readChart = async () => {
    const detail = good(await api.act('fetch', { id, what: 'outline', place }))
    const title = detail.outline?.[0]?.title
    expect(title).toContain('Quartiles')
    expect(title).toContain('Outliers')
    const { plot } = chartInFile.sheet(await given(boss, id), place).chart().spec
    if (plot.kind !== 'dots') throw new Error('Missing box')
    return plot.series.map((s) => s.y.values)
  }
  const marks = await readChart()
  const back = good(await api.act('undo', { of: [idIn(saved, 'change')], changeId: writer.changeId() }))
  expect(OfficePackage.open(await given(boss, id)).paths.some((p) => /^xl\/charts\/chart\d+\.xml$/.test(p))).toBe(false)
  good(await api.act('undo', { of: [idIn(back, 'change')], changeId: writer.changeId() }))
  expect(await readChart()).toEqual(marks)
  await boss.edit(id, [{ edit: 'setCells', at: 'Sheet1!A7', values: [[100]] }])
  expect(await readChart()).toEqual(marks)
  return marks
}
it('H14 T13 T16 compares box snapshot discovery, refusals, stale samples, retries and undo via installed SDK, HTTP and MCP [cap:SH-58] [cap:CMD-SPREADSHEET-ADD-CHART]', async () => {
  const files = await openFiles()
  try {
    const { office, acme, origin, mia } = files
    const writer = await agentOf(mia),
      viewer = await agentOf(await joins(office, acme, 'reader', 'viewer')),
      outsider = await agentOf((await company(office, 'elsewhere')).boss)
    const using = (make: Connect) => compare(files, writer, viewer, outsider, make)
    const sdk = await withInstalledClient(using)
    expect(sdk).toEqual([[2.5, 2.5, 5.5, 5.5, 2.5], [4, 4], [2.5, 1, 1, 1], [5.5, 6, 6, 6], [20]])
    const http = await using((who) => actionClient((name, body) => overHttp(who, origin).caller.send(name, body)))
    const mcp = await using((who) => actionClient((name, body) => overMcp(who, origin).send(name, body)))
    expect(http).toEqual(sdk)
    expect(mcp).toEqual(sdk)
  } finally {
    await files.close()
  }
}, 120000)
