import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { joinedTypes, pdfPages } from '@office/server'
import { agentOf, company, makePlace, openOffice } from './test-office.ts'
import { askMcp } from './over-mcp.ts'

const tools = Schema.Struct({
  result: Schema.Struct({
    tools: Schema.Array(
      Schema.Struct({
        name: Schema.String,
        title: Schema.String,
        description: Schema.String,
        inputSchema: Schema.Unknown,
      }),
    ),
  }),
})
it('T16 publishes PDF navigation independently of presentation support to writing MCP clients [cap:PD-03] [cap:ACTION-SESSION]', async () => {
  const defaults = await joinedTypes(new URL('../../../draw/fonts/', import.meta.url))
  for (const [types, pdf, deck] of [
    [[pdfPages()], true, false],
    [defaults, false, true],
    [[...defaults, pdfPages()], true, true],
  ] as const) {
    const place = await makePlace(),
      office = openOffice(place, { types })
    try {
      const { port } = await office.listen({ port: 0 })
      const { boss } = await company(office, 'reading')
      const list = async (readOnly: boolean) => {
        const agent = await agentOf(boss, readOnly)
        const response = await askMcp('http://127.0.0.1:' + port, agent.key, 'tools/list')
        return Schema.decodeUnknownSync(tools)(response.json).result.tools.filter((tool) => tool.name === 'session')
      }
      expect(await list(true)).toEqual([])
      const available = await list(false)
      expect(available).toHaveLength(1)
      const [item] = available
      expect(item?.title.includes('PDF')).toBe(pdf)
      expect(item?.description.includes('pdf.navigate')).toBe(pdf)
      const schema = JSON.stringify(item?.inputSchema)
      expect(schema.includes('pdf.navigate')).toBe(pdf)
      expect(schema.includes('allowControl')).toBe(deck)
    } finally {
      await office.close()
      await place.drop()
    }
  }
}, 120_000)
