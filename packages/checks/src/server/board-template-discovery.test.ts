import { boardFrames } from '@office/server'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { Browser } from './browser.ts'
import { askMcp } from './over-mcp.ts'
import { agentOf, company, makePlace, openOffice } from './test-office.ts'

it('T16 A07 advertises template metadata to HTTP and MCP only on hosts serving Boards [cap:BO-07] [cap:BO-07-EXT]', async () => {
  const place = await makePlace()
  let service = openOffice(place)
  try {
    const { port } = await service.listen({ port: 0 })
    const origin = 'http://127.0.0.1:' + port
    const actor = await agentOf((await company(service, 'library')).boss)
    const input = z.object({ properties: z.object({ boardTemplate: z.unknown().optional() }) })
    const catalog = z.object({ actions: z.object({ create: z.object({ input }) }) })
    const listing = z.object({
      result: z.object({ tools: z.array(z.object({ name: z.string(), inputSchema: z.unknown() })) }),
    })
    const advertised = async () => {
      const { actions } = catalog.parse((await new Browser(origin).get('/v1/description')).json)
      const { tools } = listing.parse((await askMcp(origin, actor.key, 'tools/list')).json).result
      expect(input.parse(tools.find((tool) => tool.name === 'create')?.inputSchema)).toEqual(actions.create.input)
      return actions.create.input.properties.boardTemplate
    }
    expect(await advertised()).toBeUndefined()
    expect(
      await actor.send('create', {
        type: 'board',
        from: 'a_other',
        title: 'A',
        boardTemplate: { tags: ['Plan'] },
        changeId: actor.changeId(),
      }),
    ).toMatchObject({ refused: 'invalid' })
    await service.close()
    service = openOffice(place, { types: [boardFrames()], origin })
    await service.listen({ port })
    expect(await advertised()).toMatchObject({
      type: 'object',
      additionalProperties: false,
      properties: { tags: { type: 'array', maxItems: 32, items: { type: 'string', minLength: 1, maxLength: 64 } } },
    })
  } finally {
    await service.close()
    await place.drop()
  }
})
