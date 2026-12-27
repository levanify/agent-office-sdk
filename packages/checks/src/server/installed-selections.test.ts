import { sessionFor } from '@office/core'
import { joinedTypes } from '@office/server'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { Browser } from './browser.ts'
import { askMcp } from './over-mcp.ts'
import { agentOf, company, makePlace, openOffice } from './test-office.ts'

const withoutWidestBound = (shape: unknown): unknown =>
  JSON.parse(
    JSON.stringify(shape, (key, value: unknown) =>
      key === 'maximum' && value === Number.MAX_SAFE_INTEGER ? undefined : value,
    ),
  )

it('T16 E01 publishes only installed session controls to spreadsheet agents and HTTP readers [cap:SH-63] [cap:ACTION-SESSION]', async () => {
  const types = await joinedTypes(new URL('../../../draw/fonts/', import.meta.url))
  const place = await makePlace()
  const office = openOffice(place, { types: types.filter((t) => t.name === 'spreadsheet') })
  try {
    const { port } = await office.listen({ port: 0 })
    const origin = 'http://127.0.0.1:' + port
    const { boss } = await company(office, 'cells')
    const list = async (reader: boolean) => {
      const agent = await agentOf(boss, reader)
      const response = await askMcp(origin, agent.key, 'tools/list')
      return z
        .object({
          result: z.object({
            tools: z.array(
              z.object({ name: z.string(), title: z.string(), description: z.string(), inputSchema: z.unknown() }),
            ),
          }),
        })
        .parse(response.json)
        .result.tools.filter((t) => t.name === 'session')
    }
    expect(await list(true)).toEqual([])
    const tools = await list(false)
    expect(tools).toHaveLength(1)
    const [tool] = tools
    expect(tool?.title).toContain('selection')
    expect(tool?.description).toContain('baseRevision')
    const http = z
      .object({ actions: z.object({ session: z.object({ input: z.unknown(), reply: z.unknown() }) }) })
      .parse((await new Browser(origin).get('/v1/description')).json).actions.session
    expect(tool?.inputSchema).toEqual(withoutWidestBound(http.input))
    expect(JSON.stringify(http.reply)).toContain('"people"')
    expect(JSON.stringify(http)).not.toMatch(
      /allowControl|pdf\.navigate|document\.collapse|"pending"|"matrix"|"folded"/,
    )
    expect(JSON.stringify(http.input)).toContain('"spreadsheet.filterView"')
    for (const action of ['join', 'select', 'observe', 'leave'])
      expect(JSON.stringify(http.input)).toContain(JSON.stringify(action))
  } finally {
    await office.close()
    await place.drop()
  }
}, 120000)

it('T16 E01 names only the session controls of the installed file types for all fifteen combinations [cap:SH-63] [cap:DO-57] [cap:ACTION-SESSION]', () => {
  const selecting = new Set(['spreadsheet', 'document', 'deck'])
  const variants = [
    ['deck', 'allowControl', 'pending'],
    ['pdf', 'pdf.navigate', 'matrix'],
    ['document', 'document.collapse', 'folded'],
  ] as const
  const types = ['spreadsheet', ...variants.map(([name]) => name)]
  for (let mask = 1; mask < 16; mask++) {
    const installed = new Set<string>(types.filter((_, i) => (mask & (1 << i)) !== 0))
    const contract = sessionFor(installed)
    const input = JSON.stringify(z.toJSONSchema(contract.input, { io: 'input', unrepresentable: 'any' }))
    const reply = JSON.stringify(z.toJSONSchema(contract.reply))
    const canSelect = [...installed].some((name) => selecting.has(name))
    expect(input.includes('"baseRevision"'), 'selection').toBe(canSelect)
    expect(input.split('"join"'), 'one join command').toHaveLength(canSelect ? 2 : 1)
    expect(reply.includes('"people"'), 'selection').toBe(canSelect)
    for (const [name, request, response] of variants) {
      expect(input.includes(JSON.stringify(request)), name).toBe(installed.has(name))
      expect(reply.includes(JSON.stringify(response)), name).toBe(installed.has(name))
    }
  }
}, 120000)
