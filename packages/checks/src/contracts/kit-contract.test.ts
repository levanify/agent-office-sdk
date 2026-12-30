import { checkContract } from '@agent-kit/product/check'
import { readFile } from 'node:fs/promises'
import { fileURLToPath } from 'node:url'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { realOffice } from '../access/office-with-real-files.ts'
import { askMcp } from '../server/over-mcp.ts'
import { agentOf, company } from '../server/test-office.ts'
import { examples } from '../server/tool-examples.ts'

const file = fileURLToPath(new URL('kit-contract.json', import.meta.url))
const Tools = z.object({
    result: z.object({
      tools: z.array(
        z.looseObject({
          name: z.string(),
          inputSchema: z.looseObject({ properties: z.record(z.string(), z.unknown()) }),
          annotations: z.object({ readOnlyHint: z.boolean() }),
          _meta: z.record(z.string(), z.unknown()),
        }),
      ),
    }),
  }),
  Resources = z.object({
    result: z.object({ resources: z.array(z.object({ uri: z.string(), mimeType: z.string() })) }),
  })

it('T13 offers Agent Kit every tool that it knows from the last release, with the same shape, and none without a contract [cap:WORK-K2]', async () => {
  const its = await realOffice({ inChat: '<!doctype html><title>File</title>' })
  try {
    const { key } = await agentOf((await company(its.office, 'acme')).boss),
      { tools } = Tools.parse((await askMcp(its.origin, key, 'tools/list')).json).result,
      { resources } = Resources.parse((await askMcp(its.origin, key, 'resources/list')).json).result
    checkContract(file, { tools, resources })
    const names = tools.map(({ name }) => name).sort()
    expect(names).toEqual(Object.keys(examples).sort())
    expect(
      Object.keys(z.record(z.string(), z.unknown()).parse(JSON.parse(await readFile(file, 'utf8')))).sort(),
    ).toEqual(names)
    expect(
      tools
        .flatMap(({ name, _meta }) =>
          z.looseObject({ panel: z.literal(true) }).safeParse(_meta['kit']).success ? [name] : [],
        )
        .sort(),
    ).toEqual(['edit', 'fetch', 'undo'])
  } finally {
    await its.close()
  }
}, 120_000)
