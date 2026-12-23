import { boardFrames, contactTables, joinedTypes, pdfPages, type ServerOptions } from '@office/server'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { Browser } from './browser.ts'
import { askMcp } from './over-mcp.ts'
import { agentOf, company, makePlace, openOffice } from './test-office.ts'

const listing = z.object({
  result: z.object({ tools: z.array(z.object({ name: z.string(), description: z.string() })) }),
})
const greeting = z.object({ result: z.object({ instructions: z.string() }) })
const described = z.looseObject({
  preview: z
    .object({
      means: z.string(),
      kinds: z.array(z.object({ kind: z.string(), says: z.string(), limits: z.string() })),
    })
    .optional(),
})
const hello = { protocolVersion: '2025-06-18', capabilities: {}, clientInfo: { name: 'reader', version: '1' } }

async function told(types: ServerOptions['types']) {
  const place = await makePlace(),
    office = openOffice(place, { types })
  try {
    const { port } = await office.listen({ port: 0 })
    const origin = 'http://127.0.0.1:' + port
    const { key } = await agentOf((await company(office, 'acme')).boss)
    const { tools } = listing.parse((await askMcp(origin, key, 'tools/list')).json).result
    const tool = (name: string): string => tools.find((item) => item.name === name)?.description ?? ''
    return {
      create: tool('create'),
      edit: tool('edit'),
      download: tool('download'),
      instructions: greeting.parse((await askMcp(origin, key, 'initialize', hello)).json).result.instructions,
      preview: described.parse((await new Browser(origin).get('/v1/description')).json).preview,
    }
  } finally {
    await office.close()
    await place.drop()
  }
}
const office = await joinedTypes(new URL('../../../draw/fonts/', import.meta.url))

it('T13 T20 tells an agent over MCP and HTTP which installed kinds are a preview and what that means [cap:WORK-K2]', async () => {
  const says = await told([...office, boardFrames(), contactTables(), pdfPages()])
  for (const text of [says.create, says.instructions]) {
    for (const kind of ['Boards are in preview', 'Contact tables are in preview', 'PDF editing is in preview'])
      expect(text).toContain(kind)
    expect(text.split('Preview means')).toHaveLength(2)
    expect(text).toContain('may change without our compatibility promise')
    expect(text).toContain('Do not keep important files in it yet')
    expect(text).toContain('401 ordinary PDFs, 342 opened, and none of those could be displayed, searched or edited')
  }
  for (const kind of ['board', 'records', 'pdf']) expect(says.edit).toContain('\n' + kind + ' (preview): ')
  for (const kind of ['spreadsheet', 'deck', 'document']) expect(says.edit).toContain('\n' + kind + ': ')
  expect(says.download).not.toMatch(/preview/i)
  expect(says.preview?.kinds.map((item) => item.kind)).toEqual(['board', 'records', 'pdf'])
  expect(says.preview?.means).toContain('compatibility promise')
  for (const { limits } of says.preview?.kinds ?? []) expect(limits).toMatch(/^Known limits: /)
}, 120_000)

it('T13 C02 says nothing about a preview where only spreadsheets, decks and documents are installed [cap:WORK-K2]', async () => {
  const says = await told(office)
  expect(JSON.stringify(says)).not.toMatch(/in preview|\(preview\)|Preview means/)
  expect(says.preview).toBeUndefined()
}, 120_000)

it('T13 names only the preview kinds that this server has [cap:WORK-K2]', async () => {
  const says = await told([...office, pdfPages()])
  expect(says.preview?.kinds.map((item) => item.kind)).toEqual(['pdf'])
  expect(says.create).toContain('PDF editing is in preview')
  expect(says.create).not.toMatch(/Boards are|Contact tables are/)
}, 120_000)
