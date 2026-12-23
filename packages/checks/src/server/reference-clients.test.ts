import { actionClient, isRefusal, type OfficeActionClient } from '@office/core'
import { expect, it } from 'vitest'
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
    const id = idIn(await boss.do('create', { type: 'document', title: 'Workflow', in: files.acme.shared }))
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

    const bytes = Buffer.from(
      'iVBORw0KGgoAAAANSUhEUgAAAAgAAAAECAIAAAA8r+mnAAAAFUlEQVR4nGNQ8I/HihgGu4RC/H9sCAD6W0HxCqz0nwAAAABJRU5ErkJggg==',
      'base64',
    )
    const transfer = good(
      await client.act('upload', { name: 'Proof.png', size: bytes.length, changeId: agent.changeId() }),
    )
    const sent = await fetch(idIn(transfer, 'url'), {
      method: 'PUT',
      body: bytes,
      headers: { 'content-type': 'application/octet-stream' },
    })
    expect(sent.ok).toBe(true)
    const upload = idIn(transfer, 'uploadId')
    const photo = (description: string) => ({ picture: { upload, description } })
    await boss.edit(id, [
      {
        edit: 'insertBlocks',
        where: 'end',
        blocks: [
          { paragraph: 'See ' },
          { paragraph: 'Page ' },
          { paragraph: 'A ' },
          { paragraph: 'B ' },
          photo('North'),
          { paragraph: '' },
          photo('South'),
          { paragraph: 'Results', named: 'Heading 1' },
        ],
      },
      { edit: 'insertBreak', where: { after: 'paragraph 6' }, kind: 'section' },
    ])
    const info = good(await client.act('fetch', { id, what: 'capabilities', place: 'document.addReference' }))
      .operations?.[0]
    record(
      'discover references',
      ['allowed', true, true, true],
      [
        info?.permission,
        ...['number', 'page', 'text'].map((show) => JSON.stringify(info?.schema ?? {}).includes('"' + show + '"')),
      ],
    )
    const inspect = async (who = client) => {
      const rows = good(await who.act('fetch', { id, what: 'content' })).text ?? []
      return rows.slice(0, 4).map((x) => x.text)
    }
    const command = async (
      edits: readonly (Readonly<Record<string, unknown>> & { readonly edit: string })[],
      who = client,
    ) => {
      const base = good(await who.act('fetch', { id, what: 'outline' }))
      return {
        id,
        exactRevision: true,
        baseRevision: base.revision,
        request: base.request,
        seen: [base.seen],
        changeId: agent.changeId(),
        edits: [...edits],
      }
    }

    const add = (at: string, text: string) => ({ edit: 'addCaption', at, text })
    const ref = (at: number, to: string, show: string) => ({ edit: 'addReference', at: 'paragraph ' + at, to, show })
    const insert = good(
      client.prepare(
        'edit',
        await command([
          add('picture 1', 'North'),
          add('picture 2', 'South'),
          ref(1, 'picture 2', 'number'),
          ref(2, 'picture 2', 'page'),
          ref(3, 'Results', 'text'),
          ref(4, 'Results', 'text'),
        ]),
      ),
    )
    const first = good(await insert.send()),
      again = good(await insert.send())
    if (first.change === undefined) throw Error('Missing change')
    record('retry four references', [2, 2, true], [first.revision, again.revision, first.change === again.change])
    const before = ['See Figure 2', 'Page 2', 'A Results', 'B Results'],
      after = ['See Figure 1', 'Page 1', 'A Forecast', 'B Forecast']
    record('first results', before, await inspect())
    const stale = await command([ref(1, 'Results', 'text')])
    const move = { edit: 'moveBlocks', blocks: ['paragraph 8', 'paragraph 9'], where: { before: 'paragraph 5' } }
    const rename = { edit: 'setText', at: 'Results', text: 'Forecast' }
    const moved = good(await client.act('edit', await command([move, rename])))
    if (moved.change === undefined) throw Error('Missing move')
    record('reordered and renamed', after, await inspect())
    const reject = async (operation: string, reason: string, payload: typeof stale, who = client) => {
      const reply = await who.act('edit', payload)
      record(operation, reason, isRefusal(reply) ? reply.refused : 'accepted')
    }

    await reject('stale reference', 'changed_since', stale)
    await reject(
      'missing destination',
      'invalid',
      await command([ref(1, 'Forecast', 'text'), ref(2, 'bookmark Removed', 'text')]),
    )
    record('atomic rollback', after, await inspect())
    good(await client.act('undo', { of: [moved.change], changeId: agent.changeId() }))
    record('undo restores targets', before, await inspect())
    good(await client.act('edit', await command([move, rename])))
    record('reapplied references', after, await inspect())
    const person = await agentOf(await joins(files.office, files.acme, 'reader', 'viewer'))
    const viewer = connect(person, origin)
    record('viewer results', after, await inspect(viewer))
    await reject(
      'viewer cannot refer',
      'not_allowed',
      { ...(await command([ref(1, 'Forecast', 'text')], viewer)), changeId: person.changeId() },
      viewer,
    )
    const outsider = connect(await agentOf((await company(files.office, 'outside')).boss), origin)
    const denied = await outsider.act('fetch', { id, what: 'content' })
    if (!isRefusal(denied)) throw Error('Foreign reference disclosed')
    expect(denied.message).not.toMatch(/North|South|Forecast/)
    record('deny unrelated read', 'not_found', denied.refused)
    process.stdout.write('DO48_OBSERVATIONS ' + JSON.stringify(rows) + '\n')
    return rows.map((r) => r.actual)
  } finally {
    await files.close()
  }
}
it('W09 T13 changes live Word picture, page and heading references through the installed client [cap:DO-48]', async () => {
  await withInstalledClient(async (connect) => {
    expect(await compare('sdk', connect)).toHaveLength(12)
  })
}, 120_000)
it('W09 compares moved figure references, heading edits and permission refusals on HTTP and MCP [cap:DO-48]', async () => {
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
