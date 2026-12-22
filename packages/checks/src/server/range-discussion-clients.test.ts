import { actionClient, isRefusal, type OfficeActionClient } from '@office/core'
import type { DocumentEdit } from '@office/doc'
import { expect, it } from 'vitest'
import { given, importCopy, openFiles } from './changed-in-office.ts'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, good, idIn, joins, type Caller } from './test-office.ts'

type Connect = (who: Caller) => OfficeActionClient
async function exercise(surface: 'sdk' | 'http' | 'mcp', access: (origin: string) => Connect) {
  const files = await openFiles()
  try {
    const { boss, acme, office, origin } = files
    const actor = await agentOf(await joins(office, acme, 'casey', 'commenter'))
    const connect = access(origin),
      reviewer = connect(actor)
    const id = idIn(await boss.do('create', { type: 'document', title: 'Discussion', in: acme.shared }))
    await boss.edit(id, [{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Gross 48.2 before tax' }] }])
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
    const query = { id, what: 'comments' } as const
    const comments = async (place?: string, source = id) =>
      good(await reviewer.act('fetch', { what: 'comments', id: source, ...(place === undefined ? {} : { place }) }))
        .comments ?? []
    const ask = async (who: Caller, client: OfficeActionClient, edit: DocumentEdit) => {
      const view = good(await client.act('fetch', { id, what: 'outline' }))
      return {
        id,
        request: view.request,
        seen: [view.seen],
        baseRevision: view.revision,
        changeId: who.changeId(),
        edits: [edit],
      }
    }
    for (const edit of ['addComment', 'replyToComment', 'resolveComment']) {
      const place = 'document.' + edit
      const [operation] = good(await reviewer.act('fetch', { id, what: 'capabilities', place })).operations ?? []
      check(
        'discover ' + edit,
        [place, 'commenter', 'allowed'],
        [operation?.id, operation?.role, operation?.permission],
      )
    }
    const add = { edit: 'addComment', at: 'paragraph 1 "48.2"', text: 'Tax?' } satisfies DocumentEdit
    const viewer = await agentOf(await joins(office, acme, 'reader', 'viewer')),
      limited = connect(viewer)
    check('viewer inspection', 'not_allowed', outcome(await limited.act('fetch', query)))
    check('viewer creation', 'not_allowed', outcome(await limited.act('edit', await ask(viewer, limited, add))))
    const outside = connect(await agentOf((await company(office, 'other')).boss))
    check('foreign inspection', 'not_found', outcome(await outside.act('fetch', query)))
    good(await reviewer.act('edit', await ask(actor, reviewer, add)))
    const [root] = await comments('paragraph 1')
    if (root === undefined) throw new Error('Missing discussion')
    check(
      'comment on cited words',
      ['casey', 'paragraph 1 "48.2"', 'Tax?', true],
      [root.by, root.place, root.text, root.open],
    )
    check('invalid filter', 'invalid', outcome(await reviewer.act('fetch', { ...query, place: 'paragraph 500' })))
    const reply = { edit: 'replyToComment', comment: root.id, text: 'Confirmed' } satisfies DocumentEdit
    const stale = await ask(actor, reviewer, reply)
    await boss.edit(id, [{ edit: 'splitParagraph', at: 'paragraph 1', offset: 6 }])
    check(
      'concurrent exact revision',
      'changed_since',
      outcome(await reviewer.act('edit', { ...stale, exactRevision: true })),
    )
    check('vacated paragraph', 0, (await comments('paragraph 1')).length)
    const [moved] = await comments('paragraph 2')
    check('same thread after split', [true, 'paragraph 2 "48.2"'], [moved?.id === root.id, moved?.place])
    const request = good(reviewer.prepare('edit', await ask(actor, reviewer, reply)))
    const accepted = good(await request.send()),
      again = good(await request.send())
    check('retry reply', true, accepted.change === idIn(again, 'change'))
    await boss.edit(id, [{ edit: 'joinParagraphs', first: 'paragraph 1' }])
    const [original, response] = await comments('paragraph 1')
    check('rejoined citation', [root.place, root.place], [original?.place, response?.place])
    check(
      'single reply',
      [true, true, true, 'Confirmed', 2],
      [
        original?.id === root.id,
        response?.replyTo === root.id,
        response?.id !== root.id,
        response?.text,
        (await comments()).length,
      ],
    )
    const resolve = { edit: 'resolveComment', comment: root.id } satisfies DocumentEdit
    check('viewer resolution', 'not_allowed', outcome(await limited.act('edit', await ask(viewer, limited, resolve))))
    const closed = good(await reviewer.act('edit', await ask(actor, reviewer, resolve)))
    check(
      'resolve',
      [false, false],
      (await comments()).map((m) => m.open),
    )
    check(
      'reply to a closed thread',
      'resolved',
      outcome(await reviewer.act('edit', await ask(actor, reviewer, reply))),
    )
    const undo = good(await reviewer.act('undo', { of: [idIn(closed, 'change')], changeId: actor.changeId() }))
    check(
      'undo resolution',
      [true, true],
      (await comments()).map((m) => m.open),
    )
    good(await reviewer.act('undo', { of: [idIn(undo, 'change')], changeId: actor.changeId() }))
    check(
      'redo resolution',
      [false, false],
      (await comments()).map((m) => m.open),
    )
    const reopen = { ...resolve, open: true }
    check('viewer reopening', 'not_allowed', outcome(await limited.act('edit', await ask(viewer, limited, reopen))))
    good(await reviewer.act('edit', await ask(actor, reviewer, reopen)))
    check(
      'reopen with unchanged identities',
      [true, true, true, true],
      (await comments()).flatMap((c, i) => [c.open, c.id === (i === 0 ? root.id : response?.id)]),
    )
    process.stdout.write('RANGE_RESULTS ' + JSON.stringify(rows) + '\n')
    return rows.map((r) => r.actual)
  } finally {
    await files.close()
  }
}
it('M01 P05 carries a discussion through paragraph splits and joins, resolution and reopening with the installed SDK [cap:DO-58]', async () => {
  expect(await withInstalledClient(async (connect) => exercise('sdk', () => connect))).toHaveLength(21)
}, 120000)
it('M01 P05 carries a discussion through paragraph splits and joins, resolution and reopening over HTTP and MCP [cap:DO-58]', async () => {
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
it('M01 P05 reads a resolved thread back from a DOCX file after the cited sentence moves [cap:DO-58]', async () => {
  const files = await openFiles()
  try {
    const { boss, acme, mia } = files
    const id = idIn(await boss.do('create', { type: 'document', title: 'Discussion', in: acme.shared }))
    await boss.edit(id, [{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Gross 48.2 before tax' }] }])
    await boss.edit(id, [{ edit: 'addComment', at: 'paragraph 1 "48.2"', text: 'Correct?' }])
    const client = actionClient((name, body) => boss.send(name, body))
    const comments = async (id: string) => good(await client.act('fetch', { id, what: 'comments' })).comments ?? []
    const [root] = await comments(id)
    if (root === undefined) throw new Error('No root comment')
    await boss.edit(id, [{ edit: 'splitParagraph', at: 'paragraph 1', offset: 6 }])
    await mia.edit(id, [
      { edit: 'replyToComment', comment: root.id, text: 'Yes' },
      { edit: 'resolveComment', comment: root.id },
    ])
    const copy = await importCopy(boss, id, 'docx', await given(boss, id), acme.shared)
    for (const file of [id, copy]) {
      const all = await comments(file)
      expect(all.map((c) => [c.text, c.place, c.by, c.open])).toEqual([
        ['Correct?', 'paragraph 2 "48.2"', 'boss', false],
        ['Yes', 'paragraph 2 "48.2"', 'mia', false],
      ])
      expect(all[1]?.replyTo).toBe(all[0]?.id)
    }
  } finally {
    await files.close()
  }
}, 120000)
