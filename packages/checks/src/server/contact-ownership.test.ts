import { join } from 'node:path'
import { ownList, startServer, type Office } from '@office/server'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { sent } from './changed-in-office.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, idIn, joins, listIn, makePlace, openOffice, type Caller } from './test-office.ts'

const mail = { id: 'f_1', label: 'Email', kind: 'email', required: true }
const uploaded = {
  version: 1,
  title: 'Original',
  tables: [
    {
      definition: { id: 't_1', label: 'Friends', fields: [mail] },
      rows: [{ id: 'r_1', values: [{ field: 'f_1', display: 'A@EXAMPLE.org' }] }],
    },
  ],
}
const phone = { id: 'f_2', label: 'Mobile', kind: 'phone', required: false }
const create = { edit: 'createTable', label: 'Suppliers', fields: [phone] }
const frame = { edit: 'addFrame', label: 'Plan', x: 60, y: 50, width: 240, height: 80, clip: true }
const identity = z.object({ id: z.string() })

async function checkDiscovery(who: Caller) {
  for (const [id, operation] of [
    ['board', 'board.addFrame'],
    ['records', 'records.createTable'],
  ] as const) {
    const listed = await who.do('fetch', { id, what: 'capabilities' })
    expect(listIn(listed, 'operations', identity).map((item) => item.id)).toEqual([operation])
  }
}

async function checkFiles(who: Caller, id: string, board: string) {
  const what = 'object'
  expect(await who.read(board, { what })).toMatchObject({
    revision: 1,
    objects: [{ kind: 'frame', text: 'Plan', frame: { x: 60, y: 50, width: 240, height: 80 } }],
  })
  const headers = await who.read(id, { what })
  expect(headers).toMatchObject({
    revision: 1,
    objects: [
      { id: 't_1', text: 'Friends', fields: [mail] },
      { text: 'Suppliers', fields: [phone] },
    ],
  })
  expect(await who.read(id, { what, place: 't_1' })).toMatchObject({
    revision: 1,
    objects: [
      {
        id: 'r_1',
        record: { table: 't_1', cells: [{ field: 'f_1', display: 'A@EXAMPLE.org', value: 'A@example.org' }] },
      },
    ],
  })
  return listIn(headers, 'objects', identity).map((item) => item.id)
}

it('T16 A02 separates contact upload ownership from editor access on a production host with Boards [cap:RT-01] [cap:CMD-RECORDS-CREATE-TABLE]', async () => {
  const place = await makePlace(),
    first = openOffice(place),
    { port } = await first.listen({ port: 0 })
  await first.close()
  const address = 'http://127.0.0.1:' + port
  const published = await ownList()
  const options = {
    database: { owner: place.database.owner, password: place.database.password },
    files: join(place.folder, 'files'),
    record: join(place.folder, 'record'),
    address,
    host: '127.0.0.1',
    port,
    boardFrames: true,
    contactTables: true,
    announced: {
      ...published,
      announced: {
        ...published.announced,
        'edit records createTable': '2026-12-21',
        'edit board addFrame': '2026-12-21',
      },
    },
  }
  let office: Office | undefined
  try {
    office = (await startServer(options)).office
    const own = await company(office, 'acme')
    const uploader = await agentOf(own.boss)
    const editor = await agentOf(await joins(office, own, 'writer', 'editor'))
    const viewer = await agentOf(await joins(office, own, 'reader', 'viewer'))
    const http = overHttp(uploader, address).caller,
      mcp = overMcp(editor, address)
    await checkDiscovery(http)
    await checkDiscovery(mcp)
    const board = idIn(await http.do('create', { type: 'board', title: 'Plans', in: own.shared }))
    await mcp.edit(board, [frame])
    const bytes = new TextEncoder().encode(JSON.stringify(uploaded, null, 2) + '\n')
    const from = await sent(http, 'initial.records', bytes)
    const input = { type: 'records', title: 'Contacts', in: own.shared, from }
    for (const client of [overHttp(editor, address).caller, mcp]) {
      expect(await client.send('create', { ...input, changeId: client.changeId() })).toMatchObject({
        refused: 'not_found',
      })
      expect(await client.do('search', { type: 'records' })).toMatchObject({ results: [] })
    }
    const id = idIn(await http.do('create', input))
    await mcp.edit(id, [create])
    const ids = await checkFiles(http, id, board)
    expect(new Set(ids).size).toBe(2)
    await office.close()
    office = (await startServer(options)).office
    const read = overMcp(viewer.on(office), address)
    expect(await checkFiles(read, id, board)).toEqual(ids)
    const original = { id, format: 'original' }
    expect(await read.send('download', original)).toMatchObject({ refused: 'not_allowed' })
    const other = editor.on(office)
    for (const client of [overHttp(other, address).caller, overMcp(other, address)]) {
      const link = await client.do('download', original)
      expect(link).toMatchObject({ copy: 'full', revision: 0 })
      const response = await fetch(idIn(link, 'url'))
      expect(response.status).toBe(200)
      expect(response.headers.get('content-disposition')).toContain('initial.records')
      expect(new Uint8Array(await response.arrayBuffer())).toEqual(bytes)
    }
  } finally {
    await office?.close()
    await place.drop()
  }
}, 120_000)
