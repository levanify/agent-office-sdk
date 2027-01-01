import { actionClient, isRefusal, type OfficeActionClient } from '@office/core'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { openFiles } from './changed-in-office.ts'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, good, idIn, joins, type Caller } from './test-office.ts'

type Connect = (agent: Caller, origin: string) => OfficeActionClient
async function compare(surface: 'sdk' | 'http' | 'mcp', connect: Connect) {
  const files = await openFiles()
  try {
    const { boss, origin } = files
    const agent = await agentOf(boss)
    const client = connect(agent, origin)
    const id = idIn(await boss.do('create', { type: 'document', title: 'Marked contract', in: files.acme.shared }))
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
    const info = good(await client.act('fetch', { id, what: 'capabilities', place: 'document.setHeaderFooter' }))
      .operations?.[0]
    const properties = Schema.decodeUnknownSync(
      Schema.Struct({ properties: Schema.Record(Schema.String, Schema.Unknown) }),
    )(info?.schema).properties
    record(
      'discover watermark inputs',
      ['allowed', true, true, true],
      [
        info?.permission,
        ...['watermark', 'opacity', 'upload'].map((k) => JSON.stringify(properties['content']).includes('"' + k + '"')),
      ],
    )
    const rule = { kind: 'text', text: 'INTERNAL', opacity: 0.25 }
    const command = async (how: Readonly<Record<string, unknown>>) => {
      const answer = good(await client.act('fetch', { id, what: 'outline' }))
      return {
        id,
        baseRevision: answer.revision,
        request: answer.request,
        seen: [answer.seen],
        changeId: agent.changeId(),
        edits: [{ edit: 'setHeaderFooter', section: 'section 2', kind: 'header', content: { watermark: how } }],
      }
    }
    const stale = await command({ ...rule, text: 'Expired' })
    const apply = good(client.prepare('edit', await command(rule)))
    const [sent, retry] = [good(await apply.send()), good(await apply.send())]
    record(
      'retry watermark',
      { revision: 2, retry: 2, same: true },
      {
        revision: sent.revision,
        retry: retry.revision,
        same: sent.change !== undefined && sent.change === retry.change,
      },
    )
    async function inspect(operation: string, revision: number, marked: boolean) {
      const answer = good(await client.act('fetch', { id, what: 'outline' }))
      const cover = answer.outline?.find((entry) => entry.place === 'section 1')?.title
      const annex = answer.outline?.find((entry) => entry.place === 'section 2')?.title
      record(
        operation,
        [revision, false, marked],
        [answer.revision, cover?.includes('Watermark'), annex?.includes('Watermark: INTERNAL (25%)')],
      )
    }
    await inspect('apply to annex only', 2, true)
    const conflict = await client.act('edit', stale)
    if (!isRefusal(conflict)) throw Error('Overwrote newer mark')
    record('refuse concurrent overwrite', 'changed_since', conflict.refused)
    const invalid = await client.act('edit', await command({ ...rule, opacity: 1.1 }))
    if (!isRefusal(invalid)) throw Error('Accepted invalid opacity')
    record('reject invalid opacity', 'invalid', invalid.refused)
    await inspect('refusals preserve annex', 2, true)
    if (sent.change === undefined) throw Error('No mark change')
    const undone = good(await client.act('undo', { of: [sent.change], changeId: agent.changeId() }))
    await inspect('undo text watermark', 3, false)

    good(await client.act('undo', { of: [idIn(undone, 'change')], changeId: agent.changeId() }))
    await inspect('restore text watermark', 4, true)
    const person = await agentOf(await joins(files.office, files.acme, 'reader', 'viewer'))
    const viewer = connect(person, origin)
    const basis = good(await viewer.act('fetch', { id, what: 'outline' }))
    const blocked = await viewer.act('edit', {
      id,
      baseRevision: basis.revision,
      request: basis.request,
      seen: [basis.seen],
      changeId: person.changeId(),
      edits: [{ edit: 'setHeaderFooter', section: 'all', kind: 'header', content: { watermark: null } }],
    })
    if (!isRefusal(blocked)) throw Error('Viewer removed mark')
    record(
      'deny viewer removal',
      { refused: 'not_allowed', revision: 4 },
      { refused: blocked.refused, revision: good(await client.act('fetch', { id, what: 'outline' })).revision },
    )
    const outsider = connect(await agentOf((await company(files.office, 'outside')).boss), origin)
    const denied = await outsider.act('fetch', { id, what: 'outline' })
    if (!isRefusal(denied)) throw Error('Foreign mark details disclosed')
    expect(denied.message).not.toMatch(/Aside|Annex|INTERNAL|Watermark/)
    record('deny unrelated read', 'not_found', denied.refused)
    const bytes = Uint8Array.from(
      atob(
        'iVBORw0KGgoAAAANSUhEUgAAAAgAAAAECAIAAAA8r+mnAAAAFUlEQVR4nGNQ8I/HihgGu4RC/H9sCAD6W0HxCqz0nwAAAABJRU5ErkJggg==',
      ),
      (c) => c.charCodeAt(0),
    )
    const target = good(
      await client.act('upload', { name: 'Stamp.png', size: bytes.length, changeId: agent.changeId() }),
    )
    const put = await fetch(idIn(target, 'url'), {
      method: 'PUT',
      body: new Uint8Array(bytes),
      headers: { 'content-type': 'application/octet-stream' },
    })
    record('authorized image upload', 200, put.status)
    const image = { kind: 'image', description: 'Test stamp', opacity: 0.4, upload: idIn(target, 'uploadId') }
    const replacement = good(await client.act('edit', await command(image)))
    record('replace text with uploaded image', 5, replacement.revision)
    const snapshot = good(await client.act('fetch', { id, what: 'outline' }))
    const title = snapshot.outline?.find((item) => item.place === 'section 2')?.title
    record(
      'inspect image without revealing asset id',
      [true, false, false],
      [
        title?.includes('Watermark: Test stamp (40%)'),
        title?.includes('INTERNAL'),
        JSON.stringify(snapshot).includes(image.upload),
      ],
    )
    process.stdout.write('DO27_OBSERVATIONS ' + JSON.stringify(rows) + '\n')
    return rows.map((r) => r.actual)
  } finally {
    await files.close()
  }
}
it('W05 T13 watermarks one section through the installed client [cap:DO-27] [cap:CMD-DOCUMENT-SET-HEADER-FOOTER]', async () => {
  await withInstalledClient(async (connect) => {
    expect(await compare('sdk', connect)).toHaveLength(13)
  })
}, 120_000)
it('W05 protects and replaces the section watermark on HTTP and MCP [cap:DO-27] [cap:CMD-DOCUMENT-SET-HEADER-FOOTER]', async () => {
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
