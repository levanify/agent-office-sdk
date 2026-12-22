import { join } from 'node:path'
import { expect, it } from 'vitest'
import { ownList, startServer, type Office } from '@office/server'
import { z } from 'zod'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, idIn, joins, listIn, makePlace, openOffice } from './test-office.ts'

it('T16 discovers, retries and restores contact records across HTTP, MCP and worker restarts [cap:RT-01]', async () => {
  const place = await makePlace(),
    first = openOffice(place),
    { port } = await first.listen({ port: 0 })
  await first.close()
  const address = 'http://127.0.0.1:' + port
  const setup = {
    database: { owner: place.database.owner, password: place.database.password },
    files: join(place.folder, 'files'),
    record: join(place.folder, 'record'),
    host: '127.0.0.1',
    address,
    port,
  }
  const operations = ['addRecord', 'createTable', 'deleteRecord', 'setField']
  const published = await ownList()
  const announced = {
    ...published,
    announced: {
      ...published.announced,
      ...Object.fromEntries(operations.map((name) => ['edit records ' + name, '2026-12-21'])),
    },
  }
  const type = 'records',
    capabilities = { id: type, what: 'capabilities' }
  let office: Office | undefined
  try {
    const settings = { ...setup, contactTables: true }
    office = (await startServer(settings)).office
    const own = await company(office, 'acme'),
      agent = await agentOf(own.boss)
    const viewer = await agentOf(await joins(office, own, 'reader', 'viewer')),
      outsider = await agentOf((await company(office, 'elsewhere')).boss)
    expect(await overHttp(agent, address).caller.send('fetch', capabilities)).toMatchObject({ operations: [] })
    await office.close()
    const enabled = { ...settings, announced }
    office = (await startServer(enabled)).office
    const who = agent.on(office),
      http = overHttp(who, address).caller,
      mcp = overMcp(who, address)
    for (const client of [http, mcp]) {
      const listed = await client.do('fetch', capabilities)
      expect(listIn(listed, 'operations', z.object({ id: z.string() })).map((item) => item.id)).toEqual(
        operations.map((name) => 'records.' + name),
      )
    }
    const id = idIn(await http.do('create', { type, title: 'People', in: own.shared }))
    expect(await mcp.do('search', { type })).toMatchObject({ results: [{ id, type, title: 'People' }] })
    const fields = [
      { id: 'f_1', kind: 'email', label: 'Work', required: true },
      { id: 'f_2', kind: 'phone', label: 'Call', required: false },
    ]
    await mcp.edit(id, [{ edit: 'createTable', label: 'Friends', fields }])
    const headers = await http.read(id, { what: 'object' })
    expect(headers).toMatchObject({ objects: [{ text: 'Friends', fields }] })
    const object = z.object({ id: z.string(), place: z.string() })
    const table = idIn(listIn(headers, 'objects', object)[0] ?? {})
    const add = {
      edit: 'addRecord',
      table,
      values: [
        { field: 'f_1', display: 'A@EXAMPLE.org' },
        { field: 'f_2', display: '+65 1234-5678' },
      ],
    }
    const input = {
      id,
      edits: [add],
      baseRevision: 1,
      changeId: http.changeId(),
      request: idIn(headers, 'request'),
      seen: [idIn(headers, 'seen')],
    }
    const answer = await http.do('edit', input)
    expect(await mcp.do('edit', input)).toMatchObject({ change: idIn(answer, 'change'), revision: 2 })
    const rows = await mcp.read(id, { what: 'object', place: table })
    const row = listIn(rows, 'objects', object)[0]
    if (row === undefined) throw new Error('Missing contact')
    const original = {
      objects: [
        {
          id: row.id,
          place: row.place,
          record: {
            table,
            cells: [
              { kind: 'email', display: 'A@EXAMPLE.org', value: 'A@example.org' },
              { kind: 'phone', display: '+65 1234-5678', value: '+6512345678' },
            ],
          },
        },
      ],
    }
    expect(rows).toMatchObject(original)
    const ask = { what: 'object', place: row.place },
      patch = { edit: 'setField', table, record: row.id, field: 'f_1', display: 'new@example.org' }
    for (const client of [http, mcp]) {
      expect(await client.tryEdit(id, [patch, { ...patch, display: 'wrong' }])).toHaveProperty('refused', 'invalid')
      expect(await client.read(id, ask)).toMatchObject({ ...original, revision: 2 })
    }
    const moved = await mcp.edit(id, [patch])
    await office.close()
    office = (await startServer(enabled)).office
    const back = overHttp(agent.on(office), address).caller
    for (const client of [overHttp(viewer.on(office), address).caller, overMcp(viewer.on(office), address)]) {
      expect(await client.read(id, ask)).toMatchObject({
        revision: 3,
        objects: [{ record: { cells: [{ value: 'new@example.org' }, { value: '+6512345678' }] } }],
      })
      expect(await client.tryEdit(id, [patch])).toHaveProperty('refused', 'not_allowed')
      expect(await client.do('fetch', { ...capabilities, id, place: 'records.setField' })).toMatchObject({
        operations: [{ permission: 'denied' }],
      })
    }
    for (const client of [overHttp(outsider.on(office), address).caller, overMcp(outsider.on(office), address)])
      expect(await client.send('fetch', { id, ...ask })).toHaveProperty('refused', 'not_found')
    expect(await back.do('undo', { of: [idIn(moved, 'change')] })).toHaveProperty('status', 'done')
    for (const client of [back, overMcp(agent.on(office), address)])
      expect(await client.read(id, ask)).toMatchObject({ ...original, revision: 4 })
  } finally {
    await office?.close()
    await place.drop()
  }
}, 120_000)
