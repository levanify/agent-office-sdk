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

    await boss.edit(id, [
      {
        edit: 'insertBlocks',
        where: 'end',
        blocks: [{ paragraph: 'Sales' }, { paragraph: 'Cost' }, { paragraph: 'Debt' }],
      },
      { edit: 'insertBreak', where: { before: 'paragraph 3' }, kind: 'section' },
    ])
    const describe = async (place: string) =>
      good(await client.act('fetch', { id, what: 'capabilities', place: 'document.' + place })).operations?.[0]
    const settings = await describe('setSection')
    record(
      'discover footnotes',
      ['allowed', 'allowed', 'allowed', true],
      [
        (await describe('addFootnote'))?.permission,
        (await describe('setFootnote'))?.permission,
        settings?.permission,
        JSON.stringify(settings?.schema ?? {}).includes('"footnoteNumbers"'),
      ],
    )
    const read = async (place: string, who = client) => good(await who.act('fetch', { id, what: 'object', place }))
    const observe = async (n: number, who = client) => {
      const entry = (await read('footnote ' + n, who)).objects?.[0]
      const note = entry?.documentNote
      if (!note) throw Error('Missing note')
      return [entry.text, note.section, note.offset, note.label, note.format, note.start, note.restart]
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
    const footnoteNumbers = { start: 4, format: 'upperRoman', restart: 'eachSect' }
    const setup = { edit: 'setSection', section: 'all', footnoteNumbers }
    const add = (n: number, text: string) => ({ edit: 'addFootnote', at: 'paragraph ' + n, text })
    const insert = good(client.prepare('edit', await command([setup, add(2, 'Later'), add(3, 'Annex')])))
    const first = good(await insert.send()),
      again = good(await insert.send())
    if (first.change === undefined) throw Error('Missing footnote change')
    record('retry both notes', [2, 2, true], [first.revision, again.revision, first.change === again.change])
    const earlier = ['Prior', 1, 5, 'IV', 'upperRoman', 4, 'eachSect']
    const later = ['Later', 1, 4, 'V', 'upperRoman', 4, 'eachSect']
    const annex = ['Annex', 2, 4, 'IV', 'upperRoman', 4, 'eachSect']
    const previous = (await read('footnote 1')).objects?.[0]
    const target = (await read('paragraph 2')).objects?.[0]
    if (!previous || !target) throw Error('Missing reference')
    const update = { edit: 'setFootnote', footnote: previous.id, text: 'Updated' }
    const stale = await command([update])
    good(await client.act('edit', await command([add(1, 'Prior')])))
    const inspect = async (who = client) => [await observe(1, who), await observe(2, who), await observe(3, who)]
    const series = [earlier, later, annex]
    record('earlier insertion and section restart', series, await inspect())
    const current = (await read('footnote 2')).objects?.[0]
    record(
      'stable note and paragraph anchors',
      [true, true],
      [current?.id === previous.id, current?.documentNote?.reference === target.id],
    )
    const reject = async (operation: string, reason: string, payload: typeof stale, who = client) => {
      const reply = await who.act('edit', payload)
      record(operation, reason, isRefusal(reply) ? reply.refused : 'accepted')
    }
    await reject('stale footnote body', 'changed_since', stale)
    await reject(
      'no nested footnotes',
      'invalid',
      await command([update, { edit: 'addFootnote', at: previous.id, text: 'Nested' }]),
    )
    record('atomic rejection', series, await inspect())
    const person = await agentOf(await joins(files.office, files.acme, 'reader', 'viewer'))
    const viewer = connect(person, origin)
    record('reader labels', series, await inspect(viewer))
    await reject(
      'viewer cannot edit',
      'not_allowed',
      { ...(await command([update], viewer)), changeId: person.changeId() },
      viewer,
    )
    good(await client.act('edit', await command([update])))
    record('revised note', ['Updated', ...later.slice(1)], await observe(2))
    const removed = good(
      await client.act('edit', await command([{ edit: 'setFootnote', footnote: 'footnote 1', text: null }])),
    )
    if (removed.change === undefined) throw Error('No removal')
    record(
      'renumber after deletion',
      [['Updated', 1, 4, 'IV', 'upperRoman', 4, 'eachSect'], annex],
      [await observe(1), await observe(2)],
    )
    good(await client.act('undo', { of: [removed.change], changeId: agent.changeId() }))
    record('undo renumbering', [earlier, ['Updated', ...later.slice(1)], annex], await inspect())
    const outsider = connect(await agentOf((await company(files.office, 'outside')).boss), origin)
    const denied = await outsider.act('fetch', { id, what: 'object', place: 'footnote 1' })
    if (!isRefusal(denied)) throw Error('Foreign note disclosed')
    expect(denied.message).not.toMatch(/Earlier|Later|Prior|Annex|Sales/)
    record('deny unrelated read', 'not_found', denied.refused)
    process.stdout.write('DO44_OBSERVATIONS ' + JSON.stringify(rows) + '\n')
    return rows.map((r) => r.actual)
  } finally {
    await files.close()
  }
}
it('W05 T13 edits and undoes Word footnotes across sections through the installed client [cap:CMD-DOCUMENT-ADD-FOOTNOTE] [cap:CMD-DOCUMENT-SET-FOOTNOTE] [cap:DO-44]', async () => {
  await withInstalledClient(async (connect) => {
    expect(await compare('sdk', connect)).toHaveLength(13)
  })
}, 120_000)
it('W05 compares Word footnote numbering and permissions on HTTP and MCP [cap:CMD-DOCUMENT-ADD-FOOTNOTE] [cap:CMD-DOCUMENT-SET-FOOTNOTE] [cap:DO-44]', async () => {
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
