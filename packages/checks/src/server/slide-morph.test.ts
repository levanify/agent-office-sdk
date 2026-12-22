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
  for (const [i, slide] of ['Slide 1', 'Slide 2'].entries()) {
    await boss.edit(id, [{ edit: 'addSlide', layout: 'Blank', where: 'end' }])
    await boss.edit(id, [
      {
        edit: 'addShape',
        slide,
        kind: 'rect',
        name: '!!Revenue',
        position: { x: 20 + i * 400, y: 80, width: 240, height: 100 },
      },
    ])
  }
  const place = 'Slide 2/!!Revenue'
  const api = make(writer),
    readOnly = make(viewer),
    other = make(outsider)
  const detail = { id, what: 'capabilities', place: 'deck.setSlide' } as const
  const described = good(await api.act('fetch', detail)).operations?.[0]
  expect(described?.permission).toBe('allowed')
  expect(JSON.stringify(described?.schema)).toContain('transition')
  expect(JSON.stringify(described?.schema)).toContain('morph')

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

  const actionEdit = { edit: 'setSlide', slide: 'Slide 2', transition: 'morph' }
  const limited = good(await readOnly.act('fetch', ask))
  expect(reason(await readOnly.act('edit', { ...basis(viewer, limited), edits: [actionEdit] }))).toBe('not_allowed')
  expect(reason(await other.act('fetch', ask))).toBe('not_found')

  const bad = { ...actionEdit, transition: 'bogus' }
  expect(reason(await api.act('edit', { ...basis(writer, before), edits: [bad] }))).toBe('invalid')
  expect((await read()).revision).toBe(before.revision)
  await boss.edit(id, [{ edit: 'setSlide', slide: 'Slide 1', transition: 'fade' }])
  expect(reason(await api.act('edit', { ...basis(writer, before), edits: [actionEdit] }))).toBe('changed_since')
  const pending = good(api.prepare('edit', { ...basis(writer, await read()), edits: [actionEdit] }))
  const saved = good(await pending.send())
  expect(good(await pending.send()).change).toBe(saved.change)
  const point = (await read()).text?.[0]?.morph
  expect(point).toEqual({ match: 'name', from: 'Slide 1/!!Revenue' })
  expect(good(await readOnly.act('fetch', ask)).text?.[0]?.morph).toEqual(point)
  const back = good(await api.act('undo', { of: [idIn(saved, 'change')], changeId: writer.changeId() }))
  expect((await read()).text?.[0]).not.toHaveProperty('morph')
  good(await api.act('undo', { of: [idIn(back, 'change')], changeId: writer.changeId() }))
  expect((await read()).text?.[0]?.morph).toEqual(point)
  return point
}
it('D06 T13 T16 compares saved slide morph targets through the installed SDK, HTTP and MCP across roles [cap:SL-40] [cap:CMD-DECK-SET-SLIDE]', async () => {
  const files = await openFiles()
  try {
    const { office, acme, origin, mia } = files
    const writer = await agentOf(mia),
      viewer = await agentOf(await joins(office, acme, 'reader', 'viewer')),
      outsider = await agentOf((await company(office, 'elsewhere')).boss)
    const using = (make: Connect) => compare(files, writer, viewer, outsider, make)
    const sdk = await withInstalledClient(using)
    expect(sdk).toEqual({ match: 'name', from: 'Slide 1/!!Revenue' })
    const http = await using((who) => actionClient((name, body) => overHttp(who, origin).caller.send(name, body)))
    const mcp = await using((who) => actionClient((name, body) => overMcp(who, origin).send(name, body)))
    expect(http).toEqual(sdk)
    expect(mcp).toEqual(sdk)
  } finally {
    await files.close()
  }
}, 120000)
