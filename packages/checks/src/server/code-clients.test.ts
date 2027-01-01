import { readAs, actionClient, isRefusal, type OfficeActionClient } from '@office/core'
import { expect, it } from 'vitest'
import { Result, Schema } from 'effect'
import { openFiles } from './changed-in-office.ts'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, good, idIn, type Caller } from './test-office.ts'

const source = '{\n\t"rate": 3,  \n\n  "paid": true\n}  '
const sample = Schema.Struct({
  properties: Schema.Struct({
    source: Schema.Struct({ type: Schema.Literal('string') }),
    language: Schema.Struct({ enum: Schema.Array(Schema.String) }),
    theme: Schema.Struct({ enum: Schema.Array(Schema.String) }),
  }),
})
const schema = Schema.Struct({
  properties: Schema.Struct({ text: Schema.Struct({ anyOf: Schema.Array(Schema.Unknown) }) }),
})

type Connect = (agent: Caller, origin: string) => OfficeActionClient
async function compare(surface: 'sdk' | 'http' | 'mcp', connect: Connect) {
  const files = await openFiles()
  try {
    const { boss, origin } = files
    const agent = await agentOf(boss)
    const client = connect(agent, origin)
    const id = idIn(await boss.do('create', { type: 'document', title: 'Source' }))
    await boss.edit(id, [{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Before' }] }])
    const rows: {
      readonly surface: string
      readonly operation: string
      readonly actual: unknown
      readonly expected: unknown
    }[] = []
    function record(operation: string, expected: unknown, actual: unknown) {
      expect(actual).toEqual(expected)
      rows.push({ surface, operation, actual, expected })
    }
    const info = good(await client.act('fetch', { id, what: 'capabilities', place: 'document.setText' }))
    const [edit] = info.operations ?? []
    const choices = Schema.decodeUnknownSync(schema)(edit?.schema).properties.text.anyOf
    const styles = Schema.decodeUnknownSync(sample)(
      choices.find((choice) => Result.isSuccess(readAs(sample, choice))),
    ).properties
    record(
      'discover source',
      { permission: 'allowed', language: ['plain', 'json'], theme: ['light', 'dark'] },
      { permission: edit?.permission, language: styles.language.enum, theme: styles.theme.enum },
    )
    const ask = { id, what: 'object', place: 'paragraph 1' } as const
    const read = async () => good(await client.act('fetch', ask))
    const start = await read()
    const at = start.objects?.[0]?.id
    if (at === undefined) throw Error('Missing paragraph')
    record(
      'inspect paragraph',
      { revision: 1, text: 'Before' },
      { revision: start.revision, text: start.objects?.[0]?.text },
    )
    function command(reply: typeof start, language: string, theme: string) {
      return {
        id,
        baseRevision: reply.revision,
        changeId: agent.changeId(),
        request: reply.request,
        seen: [reply.seen],
        edits: [{ edit: 'setText', at, text: { source, language, theme } }],
      }
    }
    const dark = good(client.prepare('edit', command(start, 'json', 'dark')))
    const first = good(await dark.send())
    const again = good(await dark.send())
    record(
      'apply and retry JSON',
      { revision: 2, repeat: 2, sameChange: true },
      {
        revision: first.revision,
        repeat: again.revision,
        sameChange: typeof first.change === 'string' && again.change === first.change,
      },
    )
    async function inspect(operation: string, revision: number, expected: readonly string[]) {
      const reply = await read()
      const item = reply.objects?.[0]
      const colours = ['"rate"', '3', 'true'].map((word) => {
        const offset = source.indexOf(word)
        return item?.runs?.find((r) => r.from <= offset && r.to > offset)?.colour?.toUpperCase()
      })
      record(
        operation,
        { revision, same: true, text: source, fonts: ['Liberation Mono'], colours: expected },
        {
          revision: reply.revision,
          same: item?.id === at,
          text: item?.text,
          fonts: [...new Set(item?.runs?.map((r) => r.font))],
          colours,
        },
      )
      return reply
    }
    const styled = await inspect('read JSON dark', 2, ['#8EC9FF', '#CBB5FF', '#FFB885'])
    const invalid = await client.act('edit', command(styled, 'unsupported', 'light'))
    if (!isRefusal(invalid)) throw Error('Accepted an invalid language')
    record(
      'reject invalid language',
      { refused: 'invalid', revision: 2 },
      { refused: invalid.refused, revision: (await read()).revision },
    )
    const changed = good(await client.act('edit', command(styled, 'plain', 'light')))
    record(
      'switch to plain light',
      { revision: 3, status: 'done' },
      { revision: changed.revision, status: changed.status },
    )
    await inspect('read plain light', 3, ['#20262D', '#20262D', '#20262D'])
    const outside = connect(await agentOf((await company(files.office, 'guest')).boss), origin)
    const denied = await outside.act('fetch', ask)
    if (!isRefusal(denied)) throw Error('An unrelated agent could read the code')
    expect(denied.message).not.toMatch(/"rate"|"paid"|Before/)
    record('deny unrelated tenant', { refused: 'not_found' }, { refused: denied.refused })
    process.stdout.write('DO10_OBSERVATIONS ' + JSON.stringify(rows) + '\n')
    return rows.map((row) => row.actual)
  } finally {
    await files.close()
  }
}

it('W01 T13 discovers, applies and retries source styling through an installed typed client [cap:DO-10]', async () => {
  await withInstalledClient(async (connect) => {
    expect(await compare('sdk', connect)).toHaveLength(8)
  })
}, 120_000)

it('W01 reads and restyles the same literal code over authenticated HTTP and MCP [cap:DO-10]', async () => {
  const http = await compare('http', (agent, origin) => {
    const caller = overHttp(agent, origin).caller
    return actionClient((name, body) => caller.send(name, body))
  })
  const mcp = await compare('mcp', (agent, origin) => {
    const caller = overMcp(agent, origin)
    return actionClient((name, body) => caller.send(name, body))
  })
  expect(mcp).toEqual(http)
}, 120_000)
