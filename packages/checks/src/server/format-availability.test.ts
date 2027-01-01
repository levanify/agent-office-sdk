import { fileKinds, fileKindForName } from '@office/core'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { openFiles } from './changed-in-office.ts'
import { overHttp } from './over-http.ts'
import { askMcp, overMcp } from './over-mcp.ts'
import { agentOf } from './test-office.ts'

const ToolList = Schema.Struct({
  result: Schema.Struct({
    tools: Schema.Array(
      Schema.Struct({
        name: Schema.String,
        inputSchema: Schema.Struct({
          properties: Schema.Struct({ type: Schema.optional(Schema.Struct({ enum: Schema.Array(Schema.String) })) }),
        }),
      }),
    ),
  }),
})

it('U01 T16 advertises only installed file providers and refuses unavailable kinds before creating a file', async () => {
  const files = await openFiles(),
    { boss, acme, origin } = files
  try {
    const agent = await agentOf(boss),
      mcp = overMcp(agent, origin),
      http = overHttp(agent, origin).caller
    const { tools } = Schema.decodeUnknownSync(ToolList)((await askMcp(origin, agent.key, 'tools/list')).json).result
    expect(tools.find((t) => t.name === 'create')?.inputSchema.properties.type?.enum).toEqual([...fileKinds, 'folder'])
    for (const type of ['board', 'records', 'pdf']) {
      expect(fileKindForName('example.' + type)).toBeUndefined()
      for (const client of [http, mcp])
        expect(
          await client.send('create', {
            type,
            title: 'Unsupported kind',
            in: acme.shared,
            changeId: client.changeId(),
          }),
        ).toMatchObject({ refused: 'invalid' })
    }
  } finally {
    await files.close()
  }
}, 120_000)
