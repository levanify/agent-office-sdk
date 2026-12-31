import { byDefault, fileFormats, fileKinds } from '@office/core'
import { OfficePackage } from '@office/ooxml'
import { Contract, describeAll, joinedTypes, registryOf } from '@office/server'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { Browser } from './browser.ts'
import { given, textsOf } from './changed-in-office.ts'
import { overHttp } from './over-http.ts'
import { askMcp, overMcp } from './over-mcp.ts'
import { agentOf, company, idIn, makePlace, openOffice } from './test-office.ts'

const fonts = new URL('../../../draw/fonts/', import.meta.url)
const choices = Schema.Struct({
  properties: Schema.Struct({ type: Schema.Struct({ enum: Schema.Array(Schema.String) }) }),
  required: byDefault(Schema.Array(Schema.String), []),
})
const action = Schema.Struct({ input: choices, does: Schema.String })
const kinds = Schema.Struct({
  reply: Schema.Struct({
    properties: Schema.Struct({
      type: Schema.Struct({ 'x-known': Schema.Array(Schema.String), description: Schema.String }),
    }),
  }),
})
const known = Schema.Struct({ actions: Schema.Struct({ create: kinds, fetch: kinds }) })
const catalog = Schema.Struct({ actions: Schema.Struct({ create: action, search: action }) })
const tools = Schema.Struct({
  result: Schema.Struct({
    tools: Schema.Array(
      Schema.Struct({ name: Schema.String, description: Schema.String, inputSchema: Schema.Unknown }),
    ),
  }),
})

it('T13 T20 keeps creation and search choices local to the installed providers [cap:WORK-K2]', async () => {
  const all = await joinedTypes(fonts),
    contract = new Contract()
  const list = (kinds: readonly string[]) =>
    Schema.decodeUnknownSync(catalog)(
      describeAll(contract, 'now', registryOf(all.filter((t) => kinds.includes(t.name))), []),
    ).actions
  for (const installed of [['document'], ['spreadsheet', 'deck'], [], fileKinds]) {
    const { create, search } = list(installed)
    expect(create.input.properties.type.enum).toEqual([...installed, 'folder'])
    expect(search.input.properties.type.enum).toEqual([...installed, 'folder'])
    expect(create.input.required).toContain('type')
    expect(search.input.required).not.toContain('type')
    const said = Schema.decodeUnknownSync(known)(
      describeAll(contract, 'now', registryOf(all.filter((t) => installed.includes(t.name))), []),
    ).actions
    for (const { reply } of [said.create, said.fetch])
      expect(reply.properties.type).toEqual({
        'x-known': [...installed, 'folder', 'workspace'],
        description: 'One of ' + [...installed, 'folder', 'workspace'].join(', ') + ', or a word we add later',
      })
  }
  expect(Schema.decodeUnknownSync(choices)(contract.inputOf('create')).properties.type.enum).toEqual([
    ...fileKinds,
    'folder',
  ])
  for (const type of all) expect(type.endings).toEqual(fileFormats[type.name].endings)
})

it('T13 T20 advertises only installed choices to agents and applies a discovered document operation [cap:WORK-K2]', async () => {
  const types = (await joinedTypes(fonts)).filter((t) => t.name === 'document')
  const place = await makePlace(),
    first = openOffice(place),
    { port } = await first.listen({ port: 0 })
  await first.close()
  const origin = 'http://127.0.0.1:' + port,
    office = openOffice(place, { types, origin })
  try {
    await office.listen({ port })
    const { boss, shared } = await company(office, 'acme'),
      auth = await agentOf(boss)
    const http = overHttp(auth, origin).caller,
      mcp = overMcp(auth, origin)
    const listing = async (key: string) =>
      Schema.decodeUnknownSync(tools)((await askMcp(origin, key, 'tools/list')).json).result.tools
    const installed = await listing(auth.key),
      reads = await listing((await agentOf(boss, true)).key)
    const { actions } = Schema.decodeUnknownSync(catalog)((await new Browser(origin).get('/v1/description')).json)
    for (const name of ['create', 'search'] as const) {
      const tool = installed.find((item) => item.name === name)
      expect(Schema.decodeUnknownSync(choices)(tool?.inputSchema).properties.type.enum).toEqual(['document', 'folder'])
      expect(Schema.decodeUnknownSync(choices)(tool?.inputSchema)).toEqual(actions[name].input)
      expect(tool?.description).not.toMatch(/spreadsheet|deck/i)
    }
    expect(actions.create.does).not.toMatch(/spreadsheet|deck/i)
    expect(reads.some((item) => item.name === 'create' || item.name === 'edit')).toBe(false)
    expect(Schema.decodeUnknownSync(choices)(reads.find((item) => item.name === 'search')?.inputSchema)).toEqual(
      actions.search.input,
    )
    const hint = Schema.decodeUnknownSync(
      Schema.Struct({ properties: Schema.Struct({ id: Schema.Struct({ description: Schema.String }) }) }),
    )(installed.find((item) => item.name === 'fetch')?.inputSchema)
    expect(hint.properties.id.description).toContain('document')
    expect(hint.properties.id.description).not.toMatch(/spreadsheet|deck/i)
    const what = 'capabilities',
      operation = 'document.insertBlocks'
    for (const client of [http, mcp]) {
      expect(await client.send('fetch', { id: 'deck', what })).toHaveProperty('refused', 'unsupported')
      expect(
        await client.send('create', { type: 'deck', title: 'Missing', in: shared, changeId: client.changeId() }),
      ).toHaveProperty('refused', 'unsupported')
      expect(
        await client.send('create', { type: 'board', title: 'Unknown', in: shared, changeId: client.changeId() }),
      ).toHaveProperty('refused', 'invalid')
      expect(await client.do('fetch', { id: 'document', what, place: operation })).toMatchObject({
        capabilities: { endings: fileFormats.document.endings },
        operations: [{ id: operation, permission: 'requires_file' }],
      })
    }
    const folder = idIn(await http.do('create', { type: 'folder', title: 'Reports', in: shared }))
    const id = idIn(await mcp.do('create', { type: 'document', title: 'Report', in: folder }))
    expect(await mcp.send('fetch', { id, what, place: 'deck.addSlide' })).toHaveProperty('refused', 'invalid')
    const detail = await http.do('fetch', { id, what, place: operation })
    expect(detail).toMatchObject({ revision: 0, operations: [{ id: operation, permission: 'allowed' }] })
    await mcp.edit(id, [{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Net sales' }] }])
    expect(await textsOf(http, id)).toContain('Net sales')
    expect(OfficePackage.open(await given(http, id)).text('word/document.xml')).toContain('Net sales')
  } finally {
    await office.close()
    await place.drop()
  }
}, 120_000)
