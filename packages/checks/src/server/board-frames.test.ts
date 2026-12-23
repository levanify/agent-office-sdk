import { boardFrames } from '@office/server'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, idIn, joins, listIn, makePlace, openOffice } from './test-office.ts'

const frame = { edit: 'addFrame', label: 'Plan', x: 1e12, y: 50, width: 200, height: 100, clip: true }
const object = z.object({ id: z.string(), text: z.string() })

it('T16 discovers Board frames, retries edits and undoes ancestor motion across HTTP and MCP [cap:WORK-K2] [cap:BO-01] [cap:BO-02]', async () => {
  const place = await makePlace(),
    first = openOffice(place),
    { port } = await first.listen({ port: 0 })
  await first.close()
  const origin = 'http://127.0.0.1:' + port,
    office = openOffice(place, { types: [boardFrames()], origin })
  try {
    await office.listen({ port })
    const own = await company(office, 'acme'),
      agent = await agentOf(own.boss),
      viewer = await agentOf(await joins(office, own, 'reader', 'viewer'))
    const outsider = await agentOf((await company(office, 'elsewhere')).boss)
    const http = overHttp(agent, origin).caller,
      mcp = overMcp(agent, origin)
    const what = 'capabilities',
      operation = 'board.addFrame'
    for (const client of [http, mcp]) {
      expect(await client.send('search', { type: 'deck' })).toHaveProperty('refused', 'invalid')
      expect(await client.do('fetch', { id: 'board', what, place: operation })).toMatchObject({
        capabilities: { office: false, endings: [] },
        operations: [{ id: operation, permission: 'requires_file' }],
      })
    }
    const id = idIn(await http.do('create', { type: 'board', title: 'Plan', in: own.shared }))
    expect(await mcp.do('search', { type: 'board' })).toMatchObject({ results: [{ id, type: 'board', title: 'Plan' }] })
    const edit = { id, edits: [frame, { ...frame, label: 'Child', x: frame.x + 30, y: 60 }], changeId: mcp.changeId() }
    const look = await mcp.read(id, { what: 'outline' })
    const input = { ...edit, request: idIn(look, 'request'), seen: [idIn(look, 'seen')], baseRevision: 0 }
    const change = await mcp.do('edit', input)
    expect(await http.do('edit', input)).toMatchObject({ change: idIn(change, 'change'), revision: 1 })
    const read = await http.read(id, { what: 'object', limit: 1 })
    const parent = idIn(listIn(read, 'objects', object)[0] ?? {})
    const next = await http.read(id, { what: 'object', limit: 1, after: idIn(read, 'next') })
    const child = idIn(listIn(next, 'objects', object)[0] ?? {})
    expect(await http.edit(id, [{ edit: 'reparentFrame', id: child, parent }])).toHaveProperty('revision', 2)
    expect(await http.send('fetch', { id, what: 'object', limit: 1, after: idIn(read, 'next') })).toHaveProperty(
      'refused',
    )
    const moved = await mcp.edit(id, [{ edit: 'moveFrame', id: parent, x: -300, y: 200 }])
    const ask = { what: 'object', place: child }
    for (const client of [http, mcp])
      expect(await client.read(id, ask)).toMatchObject({
        revision: 3,
        objects: [{ id: child, frame: { parent, x: -270, y: 210 } }],
      })
    for (const client of [overHttp(viewer, origin).caller, overMcp(viewer, origin)]) {
      expect(await client.do('fetch', { id, what, place: operation })).toMatchObject({
        operations: [{ permission: 'denied' }],
      })
      expect(await client.read(id, ask)).toMatchObject({ objects: [{ text: 'Child' }] })
      expect(await client.tryEdit(id, [frame])).toHaveProperty('refused', 'not_allowed')
    }
    for (const client of [overHttp(outsider, origin).caller, overMcp(outsider, origin)])
      expect(await client.send('fetch', { id, ...ask })).toHaveProperty('refused', 'not_found')
    expect(await http.do('undo', { of: [idIn(moved, 'change')] })).toHaveProperty('status', 'done')
    expect(await mcp.read(id, ask)).toMatchObject({
      revision: 4,
      objects: [{ frame: { parent, x: frame.x + 30, y: 60 } }],
    })
  } finally {
    await office.close()
    await place.drop()
  }
}, 120_000)
