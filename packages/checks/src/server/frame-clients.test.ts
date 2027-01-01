import { actionClient, isRefusal, type OfficeActionClient } from '@office/core'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { openFiles } from './changed-in-office.ts'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, good, idIn, joins, type Caller } from './test-office.ts'

type Connect = (agent: Caller, origin: string) => OfficeActionClient
async function compare(surface: 'sdk' | 'http' | 'mcp', connect: Connect, extended = false) {
  const files = await openFiles()
  try {
    const { boss, origin } = files
    const agent = await agentOf(boss)
    const client = connect(agent, origin)
    const id = idIn(await boss.do('create', { type: 'document', title: 'Page frame', in: files.acme.shared }))
    const rows: {
      readonly surface: string
      readonly operation: string
      readonly actual: unknown
      readonly expected: unknown
    }[] = []
    function record(operation: string, expected: unknown, actual: unknown) {
      expect(actual).toEqual(expected)
      rows.push({ surface, operation, expected, actual })
    }
    await boss.edit(id, [
      { edit: 'insertBlocks', where: 'end', blocks: ['Cover', 'Annex', 'Aside'].map((paragraph) => ({ paragraph })) },
      { edit: 'insertBreak', kind: 'section', where: { before: 'paragraph 2' } },
    ])
    const info = good(await client.act('fetch', { id, what: 'capabilities', place: 'document.setSection' }))
      .operations?.[0]
    const properties = Schema.decodeUnknownSync(
      Schema.Struct({ properties: Schema.Record(Schema.String, Schema.Unknown) }),
    )(info?.schema).properties
    record(
      'discover section binding and frame',
      ['allowed', true, true, true],
      [info?.permission, ...['border', 'gutter', 'gutterSide'].map((name) => Object.hasOwn(properties, name))],
    )
    if (extended)
      record(
        'discover border controls',
        [true, true, true],
        ['triple', 'notFirstPage', 'back'].map((key) => JSON.stringify(properties['border']).includes('"' + key + '"')),
      )
    const rule = {
      gutter: 15,
      gutterSide: 'right',
      border: extended
        ? {
            edge: 'bottom',
            line: { dash: 'triple', width: 1 },
            space: 3,
            offsetFrom: 'page',
            display: 'notFirstPage',
            zOrder: 'back',
          }
        : { edge: 'bottom', line: { dash: 'double', width: 1 }, space: 3, offsetFrom: 'page' },
    }
    const command = async (how: Readonly<Record<string, unknown>>) => {
      const answer = good(await client.act('fetch', { id, what: 'outline' }))
      return {
        id,
        baseRevision: answer.revision,
        request: answer.request,
        seen: [answer.seen],
        changeId: agent.changeId(),
        edits: [{ edit: 'setSection', section: 'section 2', ...how }],
      }
    }
    const stale = await command({ gutter: 18 })
    const apply = good(client.prepare('edit', await command(rule)))
    const [sent, retry] = [good(await apply.send()), good(await apply.send())]
    record(
      'retry section change',
      { revision: 2, retry: 2, same: true },
      {
        revision: sent.revision,
        retry: retry.revision,
        same: sent.change !== undefined && sent.change === retry.change,
      },
    )
    async function inspect(operation: string, revision: number, framed: boolean) {
      const answer = good(await client.act('fetch', { id, what: 'outline' }))
      const cover = answer.outline?.find((entry) => entry.place === 'section 1')?.title
      const annex = answer.outline?.find((entry) => entry.place === 'section 2')?.title
      record(
        operation,
        [revision, false, framed, framed, framed],
        [
          answer.revision,
          cover?.includes('gutter'),
          annex?.includes('15 pt right gutter'),
          annex?.includes(extended ? 'bottom triple' : 'bottom double'),
          annex?.includes('from page'),
        ],
      )
      if (extended)
        record(
          operation + ' display and order',
          [framed, framed],
          [annex?.includes('except the first'), annex?.includes('behind text')],
        )
    }
    await inspect('apply to annex only', 2, true)
    const conflict = await client.act('edit', stale)
    if (!isRefusal(conflict)) throw Error('Overwrote newer binding')
    record('refuse concurrent overwrite', 'changed_since', conflict.refused)
    const invalid = await client.act('edit', await command({ gutter: 1500 }))
    if (!isRefusal(invalid)) throw Error('Accepted oversized gutter')
    record('reject oversize binding', 'invalid', invalid.refused)
    await inspect('refusals preserve annex', 2, true)
    if (sent.change === undefined) throw Error('No frame change')
    const undone = good(await client.act('undo', { of: [sent.change], changeId: agent.changeId() }))
    await inspect('undo frame and binding', 3, false)

    good(await client.act('undo', { of: [idIn(undone, 'change')], changeId: agent.changeId() }))
    await inspect('restore frame and binding', 4, true)
    const person = await agentOf(await joins(files.office, files.acme, 'reader', 'viewer'))
    const viewer = connect(person, origin)
    const basis = good(await viewer.act('fetch', { id, what: 'outline' }))
    const blocked = await viewer.act('edit', {
      id,
      baseRevision: basis.revision,
      request: basis.request,
      seen: [basis.seen],
      changeId: person.changeId(),
      edits: [{ edit: 'setSection', section: 'all', border: { edge: 'all', line: 'none' } }],
    })
    if (!isRefusal(blocked)) throw Error('Viewer removed frame')
    record(
      'deny viewer removal',
      { refused: 'not_allowed', revision: 4 },
      { refused: blocked.refused, revision: good(await client.act('fetch', { id, what: 'outline' })).revision },
    )
    const outsider = connect(await agentOf((await company(files.office, 'outside')).boss), origin)
    const denied = await outsider.act('fetch', { id, what: 'outline' })
    if (!isRefusal(denied)) throw Error('Foreign frame details disclosed')
    expect(denied.message).not.toMatch(/Aside|Annex|gutter|double/)
    record('deny unrelated read', 'not_found', denied.refused)
    process.stdout.write((extended ? 'DO28_EXT_OBSERVATIONS ' : 'DO28_OBSERVATIONS ') + JSON.stringify(rows) + '\n')
    return rows.map((r) => r.actual)
  } finally {
    await files.close()
  }
}
it('W05 T13 binds and frames one section through the installed client [cap:DO-28] [cap:CMD-DOCUMENT-SET-SECTION]', async () => {
  await withInstalledClient(async (connect) => {
    expect(await compare('sdk', connect)).toHaveLength(10)
  })
}, 120_000)
it('W05 protects the binding and page border on HTTP and MCP [cap:DO-28] [cap:CMD-DOCUMENT-SET-SECTION]', async () => {
  const http = await compare('http', (agent, origin) => {
    const caller = overHttp(agent, origin).caller
    return actionClient((name, body) => caller.send(name, body))
  })
  const mcp = await compare('mcp', (agent, origin) => {
    const caller = overMcp(agent, origin)
    return actionClient((name, body) => caller.send(name, body))
  })
  expect(http).toEqual(mcp)
}, 120_000)

it('W05 T13 edits later page borders behind text with the installed SDK [cap:DO-28-EXT] [cap:DO-28] [cap:CMD-DOCUMENT-SET-SECTION]', async () => {
  await withInstalledClient(async (connect) => {
    expect(await compare('sdk', connect, true)).toHaveLength(15)
  })
}, 120_000)
it('W05 edits later page borders behind text on HTTP and MCP [cap:DO-28-EXT] [cap:DO-28] [cap:CMD-DOCUMENT-SET-SECTION]', async () => {
  const http = await compare(
    'http',
    (agent, origin) => {
      const caller = overHttp(agent, origin).caller
      return actionClient((name, body) => caller.send(name, body))
    },
    true,
  )
  const mcp = await compare(
    'mcp',
    (agent, origin) => {
      const caller = overMcp(agent, origin)
      return actionClient((name, body) => caller.send(name, body))
    },
    true,
  )
  expect(http).toEqual(mcp)
}, 120_000)
