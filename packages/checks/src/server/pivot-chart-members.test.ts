import { chart, refresh, placed, marked, initial, largest } from './pivot-chart-members.ts'
import { actionClient, isRefusal, type OfficeActionClient } from '@office/core'
import { expect, it } from 'vitest'
import { openFiles, type Files } from './changed-in-office.ts'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, good, idIn, joins, type Caller } from './test-office.ts'

type Connect = (who: Caller) => OfficeActionClient
const reason = (answer: unknown) => (isRefusal(answer) ? answer.refused : undefined)

async function compare(files: Files, writer: Caller, viewer: Caller, outsider: Caller, make: Connect) {
  const { boss, acme } = files

  const id = await placed(boss, acme.shared)
  const api = make(writer),
    readOnly = make(viewer),
    other = make(outsider)
  const detail = { id, what: 'capabilities', place: 'spreadsheet.setPivot' } as const
  const described = good(await api.act('fetch', detail)).operations?.[0]
  expect(described?.permission).toBe('allowed')
  expect(JSON.stringify(described?.schema)).toContain('chart')

  expect(good(await readOnly.act('fetch', detail)).operations?.[0]?.permission).toBe('denied')
  expect(reason(await other.act('fetch', detail))).toBe('not_found')
  const ask = { id, what: 'outline', place: chart } as const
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

  const rangeEdit = { ...refresh, rowOrder: 'largest' }
  const limited = good(await readOnly.act('fetch', ask))
  expect(reason(await readOnly.act('edit', { ...basis(viewer, limited), edits: [rangeEdit] }))).toBe('not_allowed')
  expect(reason(await other.act('fetch', ask))).toBe('not_found')

  expect(await marked(boss, id)).toEqual(initial)
  const bad = { ...refresh, chart: 'Sheet1!Unknown' }
  expect(reason(await api.act('edit', { ...basis(writer, before), edits: [bad] }))).toBe('invalid')
  expect((await read()).revision).toBe(before.revision)
  await boss.edit(id, [{ edit: 'setCells', at: 'Sheet1!C4', values: [[31]] }])
  expect(reason(await api.act('edit', { ...basis(writer, before), edits: [rangeEdit] }))).toBe('changed_since')
  const current = await read()
  const pending = good(api.prepare('edit', { ...basis(writer, current), edits: [rangeEdit] }))
  const saved = good(await pending.send())
  expect(good(await pending.send()).change).toBe(saved.change)
  const bound = await read()
  expect(bound.revision).toBe(current.revision + 1)
  expect(bound.outline?.[0]?.title).toContain('West | 31 | 8')
  expect(await marked(boss, id)).toEqual(largest)
  const change = idIn(saved, 'change')
  const back = good(await api.act('undo', { of: [change], changeId: writer.changeId() }))
  expect(await marked(boss, id)).toEqual(initial)
  good(await api.act('undo', { of: [idIn(back, 'change')], changeId: writer.changeId() }))
  expect(await marked(boss, id)).toEqual(largest)
  return bound.outline?.[0]?.title
}
it('S11 H14 T13 T16 compares pivot-linked chart identity, authorization, replies, retries and undo over the installed SDK, HTTP and MCP [cap:SH-56] [cap:CMD-SPREADSHEET-SET-PIVOT]', async () => {
  const files = await openFiles()
  try {
    const { office, acme, origin, mia } = files
    const writer = await agentOf(mia),
      viewer = await agentOf(await joins(office, acme, 'reader', 'viewer')),
      outsider = await agentOf((await company(office, 'elsewhere')).boss)
    const using = (make: Connect) => compare(files, writer, viewer, outsider, make)
    const sdk = await withInstalledClient(using)
    expect(sdk).toContain('West | 31 | 8')
    const http = await using((who) => actionClient((name, body) => overHttp(who, origin).caller.send(name, body)))
    const mcp = await using((who) => actionClient((name, body) => overMcp(who, origin).send(name, body)))
    expect(http).toEqual(sdk)
    expect(mcp).toEqual(sdk)
  } finally {
    await files.close()
  }
}, 120000)
