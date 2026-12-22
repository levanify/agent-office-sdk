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

  const id = idIn(await boss.do('create', { type: 'deck', title: 'Motion', in: acme.shared }))
  for (let i = 0; i < 3; i++) await boss.edit(id, [{ edit: 'addSlide', layout: 'Blank', where: 'end' }])
  const place = 'Slide 1/Details'
  await boss.edit(id, [
    {
      edit: 'addShape',
      slide: 'Slide 1',
      kind: 'text',
      text: 'Sales by month',
      position: { x: 100, y: 100, width: 450, height: 110 },
      name: 'Details',
    },
  ])
  const api = make(writer),
    readOnly = make(viewer),
    other = make(outsider)
  const detail = { id, what: 'capabilities', place: 'deck.setBuilds' } as const
  const described = good(await api.act('fetch', detail)).operations?.[0]
  expect(described?.permission).toBe('allowed')
  expect(JSON.stringify(described?.schema)).toContain('builds')
  expect(JSON.stringify(described?.schema)).toContain('durationMs')

  expect(good(await readOnly.act('fetch', detail)).operations?.[0]?.permission).toBe('denied')
  expect(reason(await other.act('fetch', detail))).toBe('not_found')
  const ask = { id, what: 'content', place } as const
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

  const step = { at: place, phase: 'entrance', durationMs: 400, delayMs: 100 }
  const actionEdit = { edit: 'setBuilds', slide: 'Slide 1', builds: [step] }
  const limited = good(await readOnly.act('fetch', ask))
  expect(reason(await readOnly.act('edit', { ...basis(viewer, limited), edits: [actionEdit] }))).toBe('not_allowed')
  expect(reason(await other.act('fetch', ask))).toBe('not_found')

  const bad = { ...actionEdit, builds: [step, { ...step, at: 'Slide 3/Details' }] }
  expect(reason(await api.act('edit', { ...basis(writer, before), edits: [bad] }))).toBe('invalid')
  expect((await read()).revision).toBe(before.revision)
  await boss.edit(id, [{ edit: 'setSlide', slide: 'Slide 1', transition: 'fade' }])
  expect(reason(await api.act('edit', { ...basis(writer, before), edits: [actionEdit] }))).toBe('changed_since')
  const pending = good(api.prepare('edit', { ...basis(writer, await read()), edits: [actionEdit] }))
  const saved = good(await pending.send())
  expect(good(await pending.send()).change).toBe(saved.change)
  const expected = [{ order: 1, startMs: 100, phase: 'entrance', durationMs: 400, delayMs: 100 }]
  const seek = { ...ask, place: place + '/at 300 ms' }
  expect((await read()).text?.[0]?.builds).toEqual(expected)
  const point = good(await api.act('fetch', seek)).text?.[0]?.motion
  expect(point).toEqual({ atMs: 300, opacity: 0.5, scale: 1 })
  expect(good(await readOnly.act('fetch', seek)).text?.[0]?.motion).toEqual(point)
  expect(reason(await other.act('fetch', seek))).toBe('not_found')
  const back = good(await api.act('undo', { of: [idIn(saved, 'change')], changeId: writer.changeId() }))
  expect((await read()).text?.[0]).not.toHaveProperty('builds')
  good(await api.act('undo', { of: [idIn(back, 'change')], changeId: writer.changeId() }))
  expect((await read()).text?.[0]?.builds).toEqual(expected)
  return point
}
it('D11 T13 T16 compares saved build timing and seek through the installed SDK, HTTP and MCP across roles [cap:SL-39] [cap:CMD-DECK-SET-BUILDS]', async () => {
  const files = await openFiles()
  try {
    const { office, acme, origin, mia } = files
    const writer = await agentOf(mia),
      viewer = await agentOf(await joins(office, acme, 'reader', 'viewer')),
      outsider = await agentOf((await company(office, 'elsewhere')).boss)
    const using = (make: Connect) => compare(files, writer, viewer, outsider, make)
    const sdk = await withInstalledClient(using)
    expect(sdk).toEqual({ atMs: 300, opacity: 0.5, scale: 1 })
    const http = await using((who) => actionClient((name, body) => overHttp(who, origin).caller.send(name, body)))
    const mcp = await using((who) => actionClient((name, body) => overMcp(who, origin).send(name, body)))
    expect(http).toEqual(sdk)
    expect(mcp).toEqual(sdk)
  } finally {
    await files.close()
  }
}, 120000)
