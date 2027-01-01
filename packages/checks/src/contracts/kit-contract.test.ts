import { checkContract } from '@agent-kit/product/check'
import { readFile } from 'node:fs/promises'
import { fileURLToPath } from 'node:url'
import { expect, it } from 'vitest'
import { Result, Schema } from 'effect'
import { giving, readAs } from '@office/core'
import { realOffice } from '../access/office-with-real-files.ts'
import { askMcp } from '../server/over-mcp.ts'
import { agentOf, company } from '../server/test-office.ts'
import { examples } from '../server/tool-examples.ts'

const file = fileURLToPath(new URL('kit-contract.json', import.meta.url))
const Tools = Schema.Struct({
    result: Schema.Struct({
      tools: Schema.Array(
        giving({
          name: Schema.String,
          inputSchema: giving({ properties: Schema.Record(Schema.String, Schema.Unknown) }),
          annotations: Schema.Struct({ readOnlyHint: Schema.Boolean }),
          _meta: Schema.Record(Schema.String, Schema.Unknown),
        }),
      ),
    }),
  }),
  Resources = Schema.Struct({
    result: Schema.Struct({ resources: Schema.Array(Schema.Struct({ uri: Schema.String, mimeType: Schema.String })) }),
  })

it('T13 offers Agent Kit every tool that it knows from the last release, with the same shape, and none without a contract [cap:WORK-K2]', async () => {
  const its = await realOffice({ inChat: '<!doctype html><title>File</title>' })
  try {
    const { key } = await agentOf((await company(its.office, 'acme')).boss),
      { tools } = Schema.decodeUnknownSync(Tools)((await askMcp(its.origin, key, 'tools/list')).json).result,
      { resources } = Schema.decodeUnknownSync(Resources)((await askMcp(its.origin, key, 'resources/list')).json).result
    checkContract(file, { tools, resources })
    const names = tools.map(({ name }) => name).sort()
    expect(names).toEqual(Object.keys(examples).sort())
    expect(
      Object.keys(
        Schema.decodeUnknownSync(Schema.Record(Schema.String, Schema.Unknown))(
          JSON.parse(await readFile(file, 'utf8')),
        ),
      ).sort(),
    ).toEqual(names)
    expect(
      tools
        .flatMap(({ name, _meta }) =>
          Result.isSuccess(readAs(giving({ panel: Schema.Literal(true) }), _meta['kit'])) ? [name] : [],
        )
        .sort(),
    ).toEqual(['edit', 'fetch', 'undo'])
  } finally {
    await its.close()
  }
}, 120_000)
