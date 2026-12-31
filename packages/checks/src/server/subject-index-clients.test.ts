import { actionClient, isRefusal, type OfficeActionClient } from '@office/core'
import type { DocumentEdit } from '@office/doc'
import { expect, it } from 'vitest'
import { given, openFiles, importCopy } from './changed-in-office.ts'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { Schema } from 'effect'
import { askMcp, overMcp } from './over-mcp.ts'
import { agentOf, company, whomOf, good, idIn, joins, type Caller } from './test-office.ts'

type Connect = (who: Caller) => OfficeActionClient
async function exercise(surface: 'sdk' | 'http' | 'mcp', access: (origin: string) => Connect) {
  const files = await openFiles()
  try {
    const { acme, mia, boss, office, origin } = files
    const who = await agentOf(mia),
      connect = access(origin),
      client = connect(who)
    const id = idIn(await boss.do('create', { type: 'document', title: 'Index', in: acme.shared }))
    await boss.edit(id, [
      { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Sales.' }, { paragraph: 'Costs.' }] },
    ])
    const edit = 'setSubjectIndex'
    const levels = ['Results', 'Q3']
    const mark = { edit, at: 'paragraph 1', levels, collation: 'sv' } as const satisfies DocumentEdit
    const next = { ...mark, at: 'paragraph 2' }
    const remove = { edit, at: 'paragraph 1', levels, remove: true } as const satisfies DocumentEdit
    const rows: {
      readonly surface: string
      readonly operation: string
      readonly expected: unknown
      readonly actual: unknown
    }[] = []
    const check = (operation: string, expected: unknown, actual: unknown) => {
      expect(actual, surface + ' ' + operation).toEqual(expected)
      rows.push({ surface, operation, expected, actual })
    }
    const outcome = (reply: unknown) => (isRefusal(reply) ? reply.refused : 'ok')
    const read = async (file = id) => good(await client.act('fetch', { id: file, what: 'content' }))
    const ask = async (edits: readonly DocumentEdit[], actor = who) => {
      const view = good(await connect(actor).act('fetch', { id, what: 'content' }))
      return {
        id,
        request: view.request,
        seen: [view.seen],
        baseRevision: view.revision,
        changeId: actor.changeId(),
        edits: [...edits],
      }
    }
    const viewer = await agentOf(await joins(office, acme, 'reader', 'viewer'))
    const commenter = await agentOf(await joins(office, acme, 'commenter', 'commenter'))
    const outsider = await agentOf((await company(office, 'other')).boss)
    const reader = await agentOf(mia, true)
    const place = 'document.setSubjectIndex'
    const query = { id, what: 'capabilities', place } as const
    const [operation] = good(await client.act('fetch', query)).operations ?? []
    check(
      'discover',
      [place, 'editor', 'allowed', 'denied', true],
      [
        operation?.id,
        operation?.role,
        operation?.permission,
        good(await connect(viewer).act('fetch', query)).operations?.[0]?.permission,
        JSON.stringify(operation?.schema ?? {}).includes('"remove"'),
      ],
    )
    check('different tenant', 'not_found', outcome(await connect(outsider).act('fetch', { id, what: 'content' })))
    const initial = await ask([mark, next])
    const pending = good(client.prepare('edit', initial))
    const sent = good(await pending.send()),
      again = good(await pending.send()),
      change = idIn(sent, 'change')
    check(
      'retry once',
      [true, true, true],
      [again.change === change, sent.revision === initial.baseRevision + 1, again.revision === sent.revision],
    )
    const before = await read()
    const marks = before.text?.flatMap((t) => t.subjectMarks ?? []) ?? []
    check(
      'subject mark levels',
      [levels, levels],
      marks.map((t) => t.levels),
    )
    check('distinct bookmarks', 2, new Set(marks.map((t) => t.name)).size)
    check(
      'index reaches both source paragraphs',
      true,
      JSON.stringify(before.text?.at(-1)?.subjectEntry?.destinations) === JSON.stringify(marks.map((t) => t.name)),
    )
    check(
      'deduplicated page labels',
      ['Sales.', 'Costs.', 'Subject index', 'Results › Q3  1'],
      before.text?.map((t) => t.text),
    )
    check('saved collation', 'sv', before.text?.[2]?.subjectCollation)
    const shown = good(await connect(viewer).act('fetch', { id, what: 'content' })).text
    check('no hidden fields for a viewer', 0, shown?.flatMap((item) => item.subjectMarks ?? []).length)
    for (const [role, actor] of [
      ['viewer', viewer],
      ['commenter', commenter],
    ] as const)
      check(
        role + ' removal denied',
        'not_allowed',
        outcome(await connect(actor).act('edit', await ask([remove], actor))),
      )
    const limited = await ask([remove], reader)
    if (surface === 'mcp') {
      const list = Schema.Struct({
        result: Schema.Struct({ tools: Schema.Array(Schema.Struct({ name: Schema.String })) }),
      })
      const permitted = Schema.decodeUnknownSync(list)((await askMcp(origin, reader.key, 'tools/list')).json)
      expect(permitted.result.tools.map((t) => t.name)).toEqual(['search', 'fetch', 'download', 'open'])
      const response = await askMcp(origin, reader.key, 'tools/call', { name: 'edit', arguments: limited })
      const denied = Schema.decodeUnknownSync(
        Schema.Struct({ error: Schema.Struct({ code: Schema.Int, message: Schema.String }) }),
      )(response.json)
      expect(denied.error.message).toContain('There is no tool called edit')
      expect(denied.error.code).toBe(-32602)
      check('read-only delegation denied', true, denied.error.code === -32602)
    } else {
      const reply = outcome(await connect(reader).act('edit', limited))
      expect(reply).toBe('not_allowed')
      check('read-only delegation denied', true, reply === 'not_allowed')
    }
    const inspect = async (place: string) => good(await client.act('fetch', { id, what: 'object', place })).objects?.[0]
    check('inspect mark', levels, (await inspect('paragraph 1'))?.subjectMarks?.[0]?.levels)
    check('inspect index entry', 'Results › Q3', (await inspect('paragraph 4'))?.subjectEntry?.label)
    check('duplicate mark', 'invalid', outcome(await client.act('edit', await ask([mark]))))
    check(
      'atomic missing subject',
      'invalid',
      outcome(await client.act('edit', await ask([remove, { ...remove, levels: ['Missing'] }]))),
    )
    check('same revision after refusals', true, (await read()).revision === sent.revision)
    const stale = good(client.prepare('edit', await ask([remove])))
    await boss.edit(id, [{ edit: 'setParagraphStyle', at: ['paragraph 1'], style: { align: 'centre' } }])
    check('stale mark removal', 'changed_since', outcome(await stale.send()))
    const copy = await importCopy(boss, id, 'docx', await given(boss, id), acme.shared)
    const reopened = await read(copy)
    check(
      'DOCX reopen',
      [[levels, levels], 'Results › Q3  1'],
      [reopened.text?.flatMap((t) => t.subjectMarks ?? []).map((t) => t.levels), reopened.text?.at(-1)?.text],
    )
    const removed = good(await client.act('edit', await ask([remove])))
    const after = await read()
    check(
      'one marked destination',
      [1, true],
      [
        after.text?.at(-1)?.subjectEntry?.destinations.length,
        after.text?.at(-1)?.subjectEntry?.destinations[0] === marks[1]?.name,
      ],
    )
    const history = good(await client.act('fetch', { id, what: 'history' }))
    const written = history.changes?.filter((item) => item.id === change)
    check(
      'attributed once',
      [1, true, true],
      [written?.length, written?.[0]?.request === sent.request, written?.[0]?.by.toLowerCase().includes('mia')],
    )
    good(await client.act('undo', { of: [idIn(removed, 'change')], changeId: who.changeId() }))
    const restored = await read()
    check(
      'undo restores destinations',
      true,
      JSON.stringify(restored.text?.at(-1)?.subjectEntry) === JSON.stringify(before.text?.at(-1)?.subjectEntry),
    )
    check(
      'undo restores both marks',
      [levels, levels],
      restored.text?.flatMap((t) => t.subjectMarks ?? []).map((t) => t.levels),
    )
    const revoked = good(client.prepare('edit', await ask([remove])))
    good(
      await boss.approve(
        await boss.send('share', {
          id: acme.shared,
          change: { kind: 'remove', from: whomOf(acme, 'mia') },
          changeId: boss.changeId(),
        }),
      ),
    )
    check('revoked after prepare', 'not_found', outcome(await revoked.send()))
    process.stdout.write('SUBJECT_OBSERVATIONS ' + JSON.stringify(rows) + '\n')
    return rows.map((r) => r.actual)
  } finally {
    await files.close()
  }
}
it('W06 T12 checks live subject index changes and refusals through an installed client [cap:DO-50] [cap:CMD-DOCUMENT-SET-SUBJECT-INDEX]', async () => {
  expect(await withInstalledClient(async (connect) => exercise('sdk', () => connect))).toHaveLength(24)
}, 120000)
it('W06 T12 compares subject index discovery, edits, access and undo over HTTP and MCP [cap:DO-50] [cap:CMD-DOCUMENT-SET-SUBJECT-INDEX]', async () => {
  const http = await exercise(
    'http',
    (origin) => (who) => actionClient((name, body) => overHttp(who, origin).caller.send(name, body)),
  )
  const mcp = await exercise(
    'mcp',
    (origin) => (who) => actionClient((name, body) => overMcp(who, origin).send(name, body)),
  )
  expect(mcp).toEqual(http)
}, 120000)
