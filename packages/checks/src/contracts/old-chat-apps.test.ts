import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { Ajv2020 } from 'ajv/dist/2020.js'
import { Schema } from 'effect'
import { giving } from '@office/core'
import { realOffice, type RealOffice } from '../access/office-with-real-files.ts'
import { Browser } from '../server/browser.ts'
import { overMcp } from '../server/over-mcp.ts'
import { Caller, company, idIn, numberIn, openOffice, agentOf, type Company } from '../server/test-office.ts'

const versions = ['2024-10-07', '2024-11-05', '2025-03-26', '2025-06-18', '2025-11-25'] as const
const Tools = Schema.Struct({
    result: Schema.Struct({
      tools: Schema.Array(giving({ name: Schema.String, inputSchema: Schema.Record(Schema.String, Schema.Unknown) })),
    }),
  }),
  Called = Schema.Struct({
    result: giving({
      content: Schema.Array(giving({ type: Schema.String, text: Schema.optional(Schema.String) })),
      structuredContent: Schema.Record(Schema.String, Schema.Unknown),
    }),
  })
describe('chat apps of an earlier day', () => {
  let its: RealOffice, acme: Company, agent: Caller
  beforeAll(async () => {
    its = await realOffice()
    acme = await company(its.office, 'acme')
    agent = await agentOf(acme.boss)
  }, 600_000)
  afterAll(async () => {
    await its.close()
  })
  const mcp = async (method: string, params: object = {}, version?: string) => {
    its.clock.passes(1_000)
    return new Browser(its.origin).post(
      '/mcp',
      { jsonrpc: '2.0', id: 1, method, params },
      {
        accept: 'application/json, text/event-stream',
        ...agent.shows,
        ...(version === undefined ? {} : { 'mcp-protocol-version': version }),
      },
    )
  }

  it.each(versions)('C05 speaks the MCP version %s from greeting to call', async (version) => {
    const greeted = Schema.decodeUnknownSync(
      Schema.Struct({ result: Schema.Struct({ protocolVersion: Schema.String }) }),
    )(
      (
        await mcp('initialize', {
          protocolVersion: version,
          capabilities: {},
          clientInfo: { name: 'old', version: '1' },
        })
      ).json,
    )
    expect(greeted.result.protocolVersion).toBe(version)
    expect(
      Schema.decodeUnknownSync(Tools)((await mcp('tools/list', {}, version)).json).result.tools.map(
        (tool) => tool.name,
      ),
    ).toEqual([
      'search',
      'fetch',
      'download',
      'open',
      'upload',
      'create',
      'edit',
      'undo',
      'restore',
      'merge',
      'share',
      'delete',
      'decide',
      'session',
    ])
    expect(
      Schema.decodeUnknownSync(Called)((await mcp('tools/call', { name: 'search', arguments: {} }, version)).json)
        .result.structuredContent,
    ).toHaveProperty('results')
  })
  it('C05 answers an app that names no version, an unknown one, or never greeted, in words it can act on', async () => {
    const newer = Schema.decodeUnknownSync(
      Schema.Struct({ result: Schema.Struct({ protocolVersion: Schema.String }) }),
    )(
      (
        await mcp('initialize', {
          protocolVersion: '2026-07-28',
          capabilities: {},
          clientInfo: { name: 'new', version: '1' },
        })
      ).json,
    )
    expect(newer.result.protocolVersion).toBe(versions.at(-1))
    expect((await mcp('tools/list')).status).toBe(200)
    const unknown = await mcp('tools/list', {}, '1999-01-01')
    expect([unknown.status, unknown.text]).toEqual([400, expect.stringContaining('protocol version')])
    const gone = await mcp('tools/call', { name: 'compare_files', arguments: {} })
    expect(gone.text).toContain('There is no tool called compare_files')
  })
  it('C05 takes what an app sends by a description that it saved, and gives the same text to an app that reads no structure', async () => {
    const { tools } = Schema.decodeUnknownSync(Tools)((await mcp('tools/list')).json).result,
      ajv = new Ajv2020({ strict: false, validateFormats: false })
    const book = idIn(await acme.boss.do('create', { type: 'spreadsheet', title: 'Book', in: acme.shared })),
      inputs: Readonly<Record<string, object>> = {
        search: { query: 'Book' },
        fetch: { id: book, what: 'outline' },
        download: { id: book, format: 'csv' },
        open: { id: book },
        upload: { name: 'a.txt', size: 1, changeId: 'g1-saved-1' },
        create: { type: 'folder', title: 'F', in: acme.shared, changeId: 'g1-saved-2' },
      }
    for (const [name, input] of Object.entries(inputs)) {
      expect(ajv.compile(tools.find((t) => t.name === name)?.inputSchema ?? {})(input), name).toBe(true)
      const { content, structuredContent } = Schema.decodeUnknownSync(Called)(
        (await mcp('tools/call', { name, arguments: input })).json,
      ).result
      expect(Schema.decodeUnknownSync(Schema.Unknown)(JSON.parse(content.at(-1)?.text ?? ''))).toEqual(
        structuredContent,
      )
    }
    const shown = Schema.decodeUnknownSync(Called)(
      (await mcp('tools/call', { name: 'fetch', arguments: { id: book, what: 'view' } })).json,
    ).result
    expect(shown.structuredContent).toHaveProperty('view.drawing')
    expect(Schema.decodeUnknownSync(Schema.Unknown)(JSON.parse(shown.content.at(-1)?.text ?? ''))).toEqual(
      shown.structuredContent,
    )
    expect(
      ajv.compile(tools.find((t) => t.name === 'edit')?.inputSchema ?? {})({
        id: book,
        changeId: 'g1-x',
        request: 'q_1',
        seen: ['q_1.1'],
        baseRevision: 0,
        edits: [{ edit: 'anEditOfNextYear', its: 1 }],
      }),
    ).toBe(true)
  })
  it('C02 tells Agent Kit which tools to offer, and lists a file once however many places in it match', async () => {
    const { tools } = Schema.decodeUnknownSync(Tools)((await mcp('tools/list')).json).result,
      kitOf = (name: string) => tools.find((tool) => tool.name === name)?.['_meta']
    for (const { name } of tools) expect(kitOf(name), name).toMatchObject({ kit: { v: 1 } })
    expect(kitOf('search')).toEqual({ kit: { v: 1, actionVersion: 1, retry: 'read', home: { search: 'query' } } })
    expect(kitOf('edit')).toEqual({ kit: { v: 1, actionVersion: 1, retry: 'reconcile', panel: true } })
    expect(kitOf('share')).toEqual({ kit: { v: 1, actionVersion: 1, retry: 'reconcile' } })
    expect(kitOf('open')).toMatchObject({ kit: { reference: ['id'], retry: 'read' } })
    expect(kitOf('create')).toMatchObject({ kit: { retry: 'key' } })
    const id = idIn(await acme.boss.do('create', { type: 'spreadsheet', title: 'Zebra', in: acme.shared }))
    await acme.boss.edit(id, [{ edit: 'setCells', at: 'Sheet1!A1', values: [['zebra one'], ['zebra two']] }])
    const Items = Schema.Struct({
      result: Schema.Struct({ _meta: Schema.Struct({ kit: Schema.Struct({ items: Schema.Array(Schema.Unknown) }) }) }),
    })
    const { items } = Schema.decodeUnknownSync(Items)(
      (await mcp('tools/call', { name: 'search', arguments: { query: 'zebra' } })).json,
    ).result._meta.kit
    expect(items).toHaveLength(1)
    expect(items[0]).toMatchObject({
      id,
      title: 'Zebra',
      type: 'spreadsheet',
      open: { tool: 'open', arguments: { id } },
    })
  })
  it('C05 goes on with a conversation that began before the release', async () => {
    const before = overMcp(agent, its.origin),
      id = idIn(await before.do('create', { type: 'spreadsheet', title: 'Talk' })),
      look = await before.do('fetch', { id, what: 'content' }),
      port = Number(new URL(its.origin).port)
    const input = {
      id,
      changeId: 'g1-before',
      request: idIn(look, 'request'),
      seen: [idIn(look, 'seen')],
      baseRevision: numberIn(look),
      edits: [{ edit: 'setCells', at: 'Sheet1!A1', values: [[1]] }],
    }
    const done = await before.do('edit', input)
    await its.office.close()
    const { joinedTypes } = await import('@office/server'),
      { fontFolder } = await import('../access/office-with-real-files.ts'),
      after = openOffice(its.place, { types: await joinedTypes(fontFolder), origin: its.origin, version: '0.6.0' })
    await after.listen({ port })
    expect({ ...(await before.do('edit', input)), seen: '' }).toEqual({ ...done, seen: '' })
    const next = await before.do('edit', {
      ...input,
      changeId: 'g1-after',
      baseRevision: numberIn(done),
      seen: [idIn(done, 'seen')],
      edits: [{ edit: 'setCells', at: 'Sheet1!A1', values: [[2]] }],
    })
    expect(next).toMatchObject({ status: 'done', request: input.request, revision: numberIn(done) + 1 })
    expect(await before.do('undo', { of: [input.request] })).toMatchObject({ status: 'done' })
    await after.close()
  }, 600_000)
})
