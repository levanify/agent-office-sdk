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

  const id = idIn(await boss.do('create', { type: 'deck', title: 'Links', in: acme.shared }))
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
  const detail = { id, what: 'capabilities', place: 'deck.setHyperlink' } as const
  const described = good(await api.act('fetch', detail)).operations?.[0]
  expect(described?.permission).toBe('allowed')
  expect(JSON.stringify(described?.schema)).toContain('whole')
  expect(JSON.stringify(described?.schema)).toContain('part')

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

  const rangeEdit = { edit: 'setHyperlink', at: place, part: { find: 'month' }, to: 'Slide 3' }
  const limited = good(await readOnly.act('fetch', ask))
  expect(reason(await readOnly.act('edit', { ...basis(viewer, limited), edits: [rangeEdit] }))).toBe('not_allowed')
  expect(reason(await other.act('fetch', ask))).toBe('not_found')

  const bad = { ...rangeEdit, to: 'Slide 99' }
  expect(reason(await api.act('edit', { ...basis(writer, before), edits: [bad] }))).toBe('invalid')
  expect((await read()).revision).toBe(before.revision)
  await boss.edit(id, [{ edit: 'setHyperlink', at: place, whole: true, to: 'Slide 2' }])
  expect(reason(await api.act('edit', { ...basis(writer, before), edits: [rangeEdit] }))).toBe('changed_since')
  const pending = good(api.prepare('edit', { ...basis(writer, await read()), edits: [rangeEdit] }))
  const saved = good(await pending.send())
  expect(good(await pending.send()).change).toBe(saved.change)
  const expected = [{ to: 'Slide 2' }, { to: 'Slide 3', part: { from: 9, to: 14 } }]
  const first = (await read()).text?.[0]
  expect(first).toMatchObject({ hyperlinks: expected })
  expect(good(await readOnly.act('fetch', ask)).text?.[0]).toMatchObject({ hyperlinks: expected })
  const back = good(await api.act('undo', { of: [idIn(saved, 'change')], changeId: writer.changeId() }))
  expect((await read()).text?.[0]).toMatchObject({ hyperlinks: [expected[0]] })
  good(await api.act('undo', { of: [idIn(back, 'change')], changeId: writer.changeId() }))
  expect((await read()).text?.[0]).toMatchObject({ hyperlinks: expected })
  return first?.['hyperlinks']
}
it('D07 T13 T16 compares hyperlink destinations through installed SDK, HTTP and MCP across viewer, editor and other workspace roles [cap:SL-36] [cap:CMD-DECK-SET-HYPERLINK]', async () => {
  const files = await openFiles()
  try {
    const { office, acme, origin, mia } = files
    const writer = await agentOf(mia),
      viewer = await agentOf(await joins(office, acme, 'reader', 'viewer')),
      outsider = await agentOf((await company(office, 'elsewhere')).boss)
    const using = (make: Connect) => compare(files, writer, viewer, outsider, make)
    const sdk = await withInstalledClient(using)
    expect(sdk).toEqual([{ to: 'Slide 2' }, { to: 'Slide 3', part: { from: 9, to: 14 } }])
    const http = await using((who) => actionClient((name, body) => overHttp(who, origin).caller.send(name, body)))
    const mcp = await using((who) => actionClient((name, body) => overMcp(who, origin).send(name, body)))
    expect(http).toEqual(sdk)
    expect(mcp).toEqual(sdk)
  } finally {
    await files.close()
  }
}, 120000)
