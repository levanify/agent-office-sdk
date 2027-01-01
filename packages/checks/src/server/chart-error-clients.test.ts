import { Result } from 'effect'
import { readAs, actionClient, isRefusal, type OfficeActionClient } from '@office/core'
import { deck } from '@office/deck'
import { doc } from '@office/doc'
import { sheet } from '@office/sheet'
import { OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { given, openFiles, sheetWith, type Files } from './changed-in-office.ts'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, good, idIn, joins, type Caller } from './test-office.ts'

type Connect = (who: Caller) => OfficeActionClient
const reason = (answer: unknown) => (isRefusal(answer) ? answer.refused : undefined)

const chart = 'Sheet1!Chart 1'
const errors = { plusRange: 'Sheet1!C2:C4', minusRange: 'Sheet1!D2:D4' }
const rangeEdit = { edit: 'setSeries', chart, series: 'Sales', errors, fit: 'linear' } as const
it('H14 retains numeric pairs in every host and offers error ranges only on spreadsheets [cap:SH-60] [cap:CMD-DECK-SET-SERIES] [cap:CMD-DOCUMENT-SET-SERIES] [cap:CMD-SPREADSHEET-SET-SERIES]', () => {
  for (const host of [sheet, deck, doc]) {
    const edit = host.listed('setSeries')
    const valid = (errors: unknown) =>
      edit !== undefined && Result.isSuccess(readAs(edit.input, { chart, series: 1, errors }))
    expect(valid({ plus: [1], minus: [2] })).toBe(true)
    expect(valid({ fixed: 1 })).toBe(true)
    expect(valid({ percent: 5 })).toBe(true)
    expect(valid(null)).toBe(true)
    expect(valid({ ...errors, plus: [1] })).toBe(false)
    expect(valid({ plusRange: errors.plusRange })).toBe(false)
    expect(valid(errors)).toBe(host === sheet)
  }
})
async function compare(files: Files, writer: Caller, viewer: Caller, outsider: Caller, make: Connect) {
  const { boss, acme } = files

  const id = await sheetWith(
    boss,
    'Expected sales',
    [
      ['Item', 'Sales', 'High', 'Low'],
      ['A', 11, 1, 3],
      ['B', 24, 5, 2],
      ['C', 32, 3, 6],
    ],
    acme.shared,
  )
  await boss.edit(id, [{ edit: 'addChart', on: 'Sheet1!E2', kind: 'line', data: { range: 'Sheet1!A1:B4' } }])
  const api = make(writer),
    readOnly = make(viewer),
    other = make(outsider)
  const detail = { id, what: 'capabilities', place: 'spreadsheet.setSeries' } as const
  const described = good(await api.act('fetch', detail)).operations?.[0]
  expect(described?.permission).toBe('allowed')
  expect(JSON.stringify(described?.schema)).toContain('plusRange')
  expect(JSON.stringify(described?.schema)).toContain('minusRange')
  expect(good(await readOnly.act('fetch', detail)).operations?.[0]?.permission).toBe('denied')
  expect(reason(await other.act('fetch', detail))).toBe('not_found')
  const ask = { id, what: 'outline', place: chart } as const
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

  const limited = good(await readOnly.act('fetch', ask))
  expect(reason(await readOnly.act('edit', { ...basis(viewer, limited), edits: [rangeEdit] }))).toBe('not_allowed')
  expect(reason(await other.act('fetch', ask))).toBe('not_found')
  const malformed = { ...rangeEdit, errors: { ...errors, minusRange: 'Sheet1!A2:A4' } }
  expect(reason(await api.act('edit', { ...basis(writer, initial), edits: [malformed] }))).toBe('invalid')
  expect((await read()).revision).toBe(initial.revision)
  await boss.edit(id, [{ edit: 'setCells', at: 'Sheet1!D3', values: [[13]] }])
  expect(reason(await api.act('edit', { ...basis(writer, initial), edits: [rangeEdit] }))).toBe('changed_since')
  const current = await read()
  const pending = good(api.prepare('edit', { ...basis(writer, current), edits: [rangeEdit] }))
  const saved = good(await pending.send())
  expect(good(await pending.send()).change).toBe(saved.change)
  const bound = await read()
  expect(bound.revision).toBe(current.revision + 1)
  const title = bound.outline?.[0]?.title
  expect(title).toContain('Sheet1!$C$2:$C$4')
  expect(title).toContain('Sheet1!$D$2:$D$4')
  const xml = async () => {
    const pkg = OfficePackage.open(await given(boss, id))
    return pkg.text(pkg.paths.find((p) => /^xl\/charts\/chart\d+\.xml$/.test(p)) ?? '') ?? ''
  }
  expect(await xml()).toMatch(/<c:minus>.*<c:v>13<\/c:v>.*<\/c:minus>/s)
  const change = idIn(saved, 'change')
  const back = good(await api.act('undo', { of: [change], changeId: writer.changeId() }))
  expect((await read()).outline?.[0]?.title).toBe(initial.outline?.[0]?.title)
  expect(await xml()).not.toContain('<c:errBars')
  good(await api.act('undo', { of: [idIn(back, 'change')], changeId: writer.changeId() }))
  expect((await read()).outline?.[0]?.title).toBe(title)
  await boss.edit(id, [{ edit: 'setCells', at: 'Sheet1!C4', values: [[22]] }])
  expect(await xml()).toMatch(/<c:plus>.*<c:v>22<\/c:v>.*<\/c:plus>/s)
  return title
}
it('H14 T13 T16 compares range discovery, access, retries and undo in an installed client, HTTP and MCP [cap:SH-60] [cap:CMD-SPREADSHEET-SET-SERIES]', async () => {
  const files = await openFiles()
  try {
    const { office, acme, origin, mia } = files
    const writer = await agentOf(mia),
      viewer = await agentOf(await joins(office, acme, 'reader', 'viewer')),
      outsider = await agentOf((await company(office, 'elsewhere')).boss)
    const using = (make: Connect) => compare(files, writer, viewer, outsider, make)
    const sdk = await withInstalledClient(using)
    expect(sdk).toContain('linear fit')
    const http = await using((who) => actionClient((name, body) => overHttp(who, origin).caller.send(name, body)))
    const mcp = await using((who) => actionClient((name, body) => overMcp(who, origin).send(name, body)))
    expect(http).toEqual(sdk)
    expect(mcp).toEqual(sdk)
  } finally {
    await files.close()
  }
}, 120000)
