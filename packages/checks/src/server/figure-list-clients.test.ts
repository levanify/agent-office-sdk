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
          photo('North'),
          { paragraph: 'Next' },
          photo('South'),
          { paragraph: 'Last' },
          { table: { content: [['Amount']] } },
        ],
      },
    ])
    const describe = async (edit: string) =>
      good(await client.act('fetch', { id, what: 'capabilities', place: 'document.' + edit })).operations?.[0]
    const info = await describe('insertContents')
    record(
      'discover lists',
      ['allowed', 'allowed', 'allowed', true],
      [
        (await describe('addCaption'))?.permission,
        info?.permission,
        (await describe('updateContents'))?.permission,
        JSON.stringify(info?.schema ?? {}).includes('"label"'),
      ],
    )
    const inspect = async (who = client) => {
      const rows = good(await who.act('fetch', { id, what: 'content' })).text ?? []
      return rows.filter((x) => /^(Figure|Table) [0-9]+: [A-Za-z]+\t/.test(x.text)).map((x) => x.text.split('\t')[0])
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
    const list = (label: string) => ({ edit: 'insertContents', where: 'end', title: label + ' index', label })
    const update = (n: number) => ({ edit: 'updateContents', contents: 'contents ' + n })
    const insert = good(
      client.prepare(
        'edit',
        await command([
          add('picture 1', 'North'),
          add('picture 2', 'South'),
          add('table 1', 'Total'),
          list('Figure'),
          list('Table'),
        ]),
      ),
    )
    const first = good(await insert.send()),
      again = good(await insert.send())
    if (first.change === undefined) throw Error('Missing change')
    record('retry two lists', [2, 2, true], [first.revision, again.revision, first.change === again.change])
    const before = ['Figure 1: North', 'Figure 2: South', 'Table 1: Total'],
      after = ['Figure 1: South', 'Figure 2: North', 'Table 1: Total']
    record('initial links', before, await inspect())
    const stale = await command([update(1)])
    const move = { edit: 'moveBlocks', blocks: ['paragraph 4', 'paragraph 5'], where: 'start' }
    const moved = good(await client.act('edit', await command([move])))
    if (moved.change === undefined) throw Error('Missing move')
    record('automatic reorder', after, await inspect())
    const reject = async (operation: string, reason: string, payload: typeof stale, who = client) => {
      const reply = await who.act('edit', payload)
      record(operation, reason, isRefusal(reply) ? reply.refused : 'accepted')
    }

    await reject('stale refresh', 'changed_since', stale)
    await reject('incompatible levels', 'invalid', await command([list('Chart'), { ...update(1), to: 2 }]))
    record('atomic rollback', after, await inspect())
    good(await client.act('undo', { of: [moved.change], changeId: agent.changeId() }))
    record('undo restores labels', before, await inspect())
    good(await client.act('edit', await command([move, update(1), update(2)])))
    record('explicit rebuild', after, await inspect())
    const person = await agentOf(await joins(files.office, files.acme, 'reader', 'viewer'))
    const viewer = connect(person, origin)
    record('viewer captions', after, await inspect(viewer))
    await reject(
      'viewer cannot refresh',
      'not_allowed',
      { ...(await command([update(1)], viewer)), changeId: person.changeId() },
      viewer,
    )
    const outsider = connect(await agentOf((await company(files.office, 'outside')).boss), origin)
    const denied = await outsider.act('fetch', { id, what: 'content' })
    if (!isRefusal(denied)) throw Error('Foreign list disclosed')
    expect(denied.message).not.toMatch(/North|South|Amount/)
    record('deny unrelated read', 'not_found', denied.refused)
    process.stdout.write('DO47_OBSERVATIONS ' + JSON.stringify(rows) + '\n')
    return rows.map((r) => r.actual)
  } finally {
    await files.close()
  }
}
it('W09 T13 rebuilds numbered Word figure and table lists through the installed client [cap:DO-47]', async () => {
  await withInstalledClient(async (connect) => {
    expect(await compare('sdk', connect)).toHaveLength(12)
  })
}, 120_000)
it('W09 compares figure list reordering and Word caption permissions on HTTP and MCP [cap:DO-47]', async () => {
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
