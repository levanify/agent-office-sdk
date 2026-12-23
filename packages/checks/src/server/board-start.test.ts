import { join } from 'node:path'
import { expect, it } from 'vitest'
import { ownList, startServer, type Office } from '@office/server'
import { z } from 'zod'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, idIn, listIn, makePlace, openOffice } from './test-office.ts'

it('T16 scopes Board operation discovery to host announcements and reopens frames after a production worker restart [cap:WORK-K2] [cap:BO-01] [cap:BO-02]', async () => {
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
  const operations = ['addFrame', 'lockFrame', 'moveFrame', 'renameFrame', 'reparentFrame']
  const published = await ownList()
  const announced = {
    ...published,
    announced: {
      ...published.announced,
      ...Object.fromEntries(operations.map((name) => ['edit board ' + name, '2026-12-21'])),
    },
  }
  const capabilities = { id: 'board', what: 'capabilities' }
  let office: Office | undefined
  try {
    office = (await startServer(setup)).office
    const { boss, shared } = await company(office, 'local')
    const agent = await agentOf(boss)
    expect(
      await overHttp(agent, address).caller.send('create', {
        type: 'board',
        title: 'Not installed',
        in: shared,
        changeId: agent.changeId(),
      }),
    ).toHaveProperty('refused', 'invalid')
    await office.close()
    office = (await startServer({ ...setup, boardFrames: true })).office
    const hidden = overHttp(agent.on(office), address).caller
    expect(await hidden.send('fetch', capabilities)).toMatchObject({ operations: [] })
    expect(await hidden.send('fetch', { ...capabilities, place: 'board.addFrame' })).toHaveProperty(
      'refused',
      'invalid',
    )
    await office.close()
    const enabled = { ...setup, boardFrames: true, announced }
    office = (await startServer(enabled)).office
    const who = agent.on(office),
      http = overHttp(who, address).caller,
      mcp = overMcp(who, address)
    for (const client of [http, mcp]) {
      const listed = await client.do('fetch', capabilities)
      expect(listIn(listed, 'operations', z.object({ id: z.string() })).map((item) => item.id)).toEqual(
        operations.map((name) => 'board.' + name),
      )
    }
    const id = idIn(await http.do('create', { type: 'board', title: 'World', in: shared }))
    const frame = { edit: 'addFrame', label: 'Plan', x: 1e12, y: 5, width: 240, height: 80, clip: true }
    await mcp.edit(id, [frame, { ...frame, label: 'Notes', x: 1e12 + 10, y: 20 }])
    const parts = listIn(await http.read(id, { what: 'object' }), 'objects', z.object({ id: z.string() }))
    const parent = idIn(parts[0] ?? {}),
      child = idIn(parts[1] ?? {})
    await http.edit(id, [{ edit: 'reparentFrame', id: child, parent }])
    const moved = await mcp.edit(id, [{ edit: 'moveFrame', id: parent, x: -400, y: 100 }])
    await office.close()
    office = (await startServer(enabled)).office
    const back = overHttp(agent.on(office), address).caller
    const here = { what: 'object', place: child }
    expect(await back.read(id, here)).toMatchObject({
      revision: 3,
      objects: [{ text: 'Notes', frame: { parent, x: -390, y: 115 } }],
    })
    expect(await back.do('undo', { of: [idIn(moved, 'change')] })).toHaveProperty('status', 'done')
    expect(await overMcp(agent.on(office), address).read(id, here)).toMatchObject({
      revision: 4,
      objects: [{ frame: { parent, x: 1e12 + 10, y: 20 } }],
    })
  } finally {
    await office?.close()
    await place.drop()
  }
}, 120_000)
