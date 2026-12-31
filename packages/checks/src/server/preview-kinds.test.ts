import { joinedTypes, pdfPages, type ServerOptions } from '@office/server'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { giving } from '@office/core'
import { Browser } from './browser.ts'
import { askMcp } from './over-mcp.ts'
import { agentOf, company, makePlace, openOffice } from './test-office.ts'

const listing = Schema.Struct({
  result: Schema.Struct({ tools: Schema.Array(Schema.Struct({ name: Schema.String, description: Schema.String })) }),
})
const greeting = Schema.Struct({ result: Schema.Struct({ instructions: Schema.String }) })
const described = giving({
  preview: Schema.optional(
    Schema.Struct({
      means: Schema.String,
      kinds: Schema.Array(Schema.Struct({ kind: Schema.String, says: Schema.String, limits: Schema.String })),
    }),
  ),
})
const hello = { protocolVersion: '2025-06-18', capabilities: {}, clientInfo: { name: 'reader', version: '1' } }

async function told(types: ServerOptions['types']) {
  const place = await makePlace(),
    office = openOffice(place, { types })
  try {
    const { port } = await office.listen({ port: 0 })
    const origin = 'http://127.0.0.1:' + port
    const { key } = await agentOf((await company(office, 'acme')).boss)
    const { tools } = Schema.decodeUnknownSync(listing)((await askMcp(origin, key, 'tools/list')).json).result
    const tool = (name: string): string => tools.find((item) => item.name === name)?.description ?? ''
    return {
      create: tool('create'),
      edit: tool('edit'),
      download: tool('download'),
      instructions: Schema.decodeUnknownSync(greeting)((await askMcp(origin, key, 'initialize', hello)).json).result
        .instructions,
      preview: Schema.decodeUnknownSync(described)((await new Browser(origin).get('/v1/description')).json).preview,
    }
  } finally {
    await office.close()
    await place.drop()
  }
}
const office = await joinedTypes(new URL('../../../draw/fonts/', import.meta.url))

it('T13 T20 tells an agent over MCP and HTTP which installed kinds are a preview and what that means [cap:WORK-K2]', async () => {
  const says = await told([...office, pdfPages()])
  for (const text of [says.create, says.instructions]) {
    expect(text).toContain('PDF editing is in preview')
    expect(text.split('Preview means')).toHaveLength(2)
    expect(text).toContain('may change without our compatibility promise')
    expect(text).toContain('Do not keep important files in it yet')
    expect(text).toContain('400 ordinary PDFs, all opened and their first page was displayed')
  }
  expect(says.edit).toContain('\npdf' + ' (preview): ')
  for (const kind of ['spreadsheet', 'deck', 'document']) expect(says.edit).toContain('\n' + kind + ': ')
  expect(says.download).not.toMatch(/preview/i)
  expect(says.preview?.kinds.map((item) => item.kind)).toEqual(['pdf'])
  expect(says.preview?.means).toContain('compatibility promise')
  for (const { limits } of says.preview?.kinds ?? []) expect(limits).toMatch(/^Known limits: /)
}, 120_000)

it('T13 C02 says nothing about a preview where only spreadsheets, decks and documents are installed [cap:WORK-K2]', async () => {
  const says = await told(office)
  expect(JSON.stringify(says)).not.toMatch(/in preview|\(preview\)|Preview means/)
  expect(says.preview).toBeUndefined()
}, 120_000)
