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
        blocks: ['Sales', '', 'Cost', '', 'Debt'].map((paragraph) => ({ paragraph })),
      },
      { edit: 'insertBreak', where: { after: 'paragraph 2' }, kind: 'section' },
      { edit: 'insertBreak', where: { after: 'paragraph 4' }, kind: 'section' },
    ])
    const describe = async (place: string) =>
      good(await client.act('fetch', { id, what: 'capabilities', place: 'document.' + place })).operations?.[0]
    const settings = await describe('setSection')
    record(
      'discover endnotes',
      ['allowed', 'allowed', true],
      [
        (await describe('endnote'))?.permission,
        settings?.permission,
        JSON.stringify(settings?.schema ?? {}).includes('"endnoteNumbers"'),
      ],
    )
    const read = async (place: string, who = client) => good(await who.act('fetch', { id, what: 'object', place }))
    const observe = async (n: number, who = client) => {
      const entry = (await read('endnote ' + n, who)).objects?.[0]
      const note = entry?.documentNote
      if (!note) throw Error('Missing note')
      return [
        entry.text,
        note.section,
        note.offset,
        note.label,
        note.format,
        note.start,
        note.restart,
        note.placement,
        note.kind,
      ]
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
    const setup = (n: number, placement: string) => ({
      edit: 'setSection',
      section: 'section ' + n,
      endnoteNumbers: { start: 4, format: 'upperRoman', restart: 'eachSect', placement },
    })
    const note = (at: string, text: string | null) => ({ edit: 'endnote', at, text })
    const insert = good(
      client.prepare(
        'edit',
        await command([
          setup(1, 'document'),
          setup(2, 'section'),
          setup(3, 'document'),
          note('paragraph 3', 'Later'),
          note('paragraph 5', 'Annex'),
          note('paragraph 1', 'Prior'),
        ]),
      ),
    )
    const first = good(await insert.send()),
      again = good(await insert.send())
    if (first.change === undefined) throw Error('Missing note change')
    record('retry three notes', [2, 2, true], [first.revision, again.revision, first.change === again.change])
    const label = (text: string, section: number, offset: number, placement: string) => [
      text,
      section,
      offset,
      'IV',
      'upperRoman',
      4,
      'eachSect',
      placement,
      'endnote',
    ]
    const earlier = label('Prior', 1, 5, 'document'),
      later = label('Later', 2, 4, 'section'),
      annex = label('Annex', 3, 4, 'document')
    const inspect = async (who = client) => [await observe(1, who), await observe(2, who), await observe(3, who)]
    record('initial section restarts', [earlier, later, annex], await inspect())
    const previous = (await read('endnote 2')).objects?.[0]
    const target = (await read('paragraph 3')).objects?.[0]
    if (!previous || !target) throw Error('Missing reference')
    const update = note(previous.id, 'Updated')
    const stale = await command([update])
    good(
      await client.act(
        'edit',
        await command([{ edit: 'moveBlocks', blocks: ['paragraph 3', 'paragraph 4'], where: 'start' }]),
      ),
    )
    const moved = label('Later', 1, 4, 'section'),
      second = label('Prior', 2, 5, 'document'),
      series = [moved, second, annex]
    record('section and document placement after move', series, await inspect())
    const current = (await read('endnote 1')).objects?.[0]
    record(
      'stable note and paragraph anchors',
      [true, true],
      [current?.id === previous.id, current?.documentNote?.reference === target.id],
    )
    const reject = async (operation: string, reason: string, payload: typeof stale, who = client) => {
      const reply = await who.act('edit', payload)
      record(operation, reason, isRefusal(reply) ? reply.refused : 'accepted')
    }
    await reject('stale endnote body', 'changed_since', stale)
    await reject(
      'no body offset on an endnote',
      'invalid',
      await command([update, { ...note(previous.id, 'Nested'), offset: 0 }]),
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
    const revised = label('Updated', 1, 4, 'section')
    record('revised note', revised, await observe(1))
    const removed = good(await client.act('edit', await command([note('endnote 1', null)])))
    if (removed.change === undefined) throw Error('No removal')
    record('remaining document notes', [second, annex], [await observe(1), await observe(2)])
    good(await client.act('undo', { of: [removed.change], changeId: agent.changeId() }))
    record('undo restores section note', [revised, second, annex], await inspect())
    const outsider = connect(await agentOf((await company(files.office, 'outside')).boss), origin)
    const denied = await outsider.act('fetch', { id, what: 'object', place: 'endnote 1' })
    if (!isRefusal(denied)) throw Error('Foreign note disclosed')
    expect(denied.message).not.toMatch(/Earlier|Later|Prior|Annex|Sales/)
    record('deny unrelated read', 'not_found', denied.refused)
    process.stdout.write('DO45_OBSERVATIONS ' + JSON.stringify(rows) + '\n')
    return rows.map((r) => r.actual)
  } finally {
    await files.close()
  }
}
it('W05 T13 edits and undoes Word endnotes across sections through the installed client [cap:CMD-DOCUMENT-ENDNOTE] [cap:DO-45]', async () => {
  await withInstalledClient(async (connect) => {
    expect(await compare('sdk', connect)).toHaveLength(14)
  })
}, 120_000)
it('W05 compares Word endnote numbering and permissions on HTTP and MCP [cap:CMD-DOCUMENT-ENDNOTE] [cap:DO-45]', async () => {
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
