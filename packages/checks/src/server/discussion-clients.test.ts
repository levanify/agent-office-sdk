import { actionClient, isRefusal, type OfficeActionClient } from '@office/core'
import type { WorkbookEdit } from '@office/sheet'
import { expect, it } from 'vitest'
import { given, importCopy, openFiles, sheetWith } from './changed-in-office.ts'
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
    const id = await sheetWith(
      boss,
      'Budget',
      [
        ['Item', 'Spend'],
        ['Rent', 40],
      ],
      acme.shared,
    )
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
    const ask = async (who: Caller, client: OfficeActionClient, edit: WorkbookEdit) => {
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
      const place = 'spreadsheet.' + edit
      const [operation] = good(await reviewer.act('fetch', { id, what: 'capabilities', place })).operations ?? []
      check(
        'discover ' + edit,
        [place, 'commenter', 'allowed'],
        [operation?.id, operation?.role, operation?.permission],
      )
    }
    const add = { edit: 'addComment', at: 'Sheet1!B2', text: 'Tax?' } satisfies WorkbookEdit
    const viewer = await agentOf(await joins(office, acme, 'reader', 'viewer')),
      limited = connect(viewer)
    check('viewer inspection', 'not_allowed', outcome(await limited.act('fetch', query)))
    check('viewer creation', 'not_allowed', outcome(await limited.act('edit', await ask(viewer, limited, add))))
    const outside = connect(await agentOf((await company(office, 'other')).boss))
    check('foreign inspection', 'not_found', outcome(await outside.act('fetch', query)))
    good(await reviewer.act('edit', await ask(actor, reviewer, add)))
    const [root] = await comments('Sheet1!B2')
    if (root === undefined) throw new Error('Missing discussion')
    check('comment on B2', ['casey', 'Sheet1!B2', 'Tax?', true], [root.by, root.place, root.text, root.open])
    check('invalid filter', 'invalid', outcome(await reviewer.act('fetch', { ...query, place: 'Absent!A1' })))
    const reply = { edit: 'replyToComment', comment: root.id, text: 'Confirmed' } satisfies WorkbookEdit
    const stale = await ask(actor, reviewer, reply)
    await boss.edit(id, [{ edit: 'insertRows', before: 'Sheet1!2', count: 1 }])
    check(
      'concurrent exact revision',
      'changed_since',
      outcome(await reviewer.act('edit', { ...stale, exactRevision: true })),
    )
    await boss.edit(id, [{ edit: 'moveCells', from: 'Sheet1!A3:B3', to: 'Sheet1!C5' }])
    await boss.edit(id, [{ edit: 'renameSheet', sheet: 'Sheet1', name: 'Plan' }])
    check('vacated cell', 0, (await comments('Plan!B3')).length)
    const [moved] = await comments('Plan!D5')
    check('stable thread id', true, moved?.id === root.id)
    const request = good(reviewer.prepare('edit', await ask(actor, reviewer, reply)))
    const accepted = good(await request.send()),
      again = good(await request.send())
    check('retry reply', true, accepted.change === idIn(again, 'change'))
    const [original, response] = await comments('Plan!D5')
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
    const resolve = { edit: 'resolveComment', comment: root.id } satisfies WorkbookEdit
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
    process.stdout.write('DISCUSSION_RESULTS ' + JSON.stringify(rows) + '\n')
    return rows.map((r) => r.actual)
  } finally {
    await files.close()
  }
}
it('S26 P05 carries a cell discussion through row movement, resolution and reopening with the installed SDK [cap:SH-64]', async () => {
  expect(await withInstalledClient(async (connect) => exercise('sdk', () => connect))).toHaveLength(20)
}, 120000)
it('S26 P05 carries a cell discussion through row movement, resolution and reopening over HTTP and MCP [cap:SH-64]', async () => {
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
it('S26 S04 reads a resolved thread back from an XLSX file after a row and column insertion [cap:SH-64]', async () => {
  const files = await openFiles()
  try {
    const { boss, acme, mia } = files
    const id = await sheetWith(boss, 'Discussion', [[10, 20]], acme.shared)
    await boss.edit(id, [{ edit: 'addComment', at: 'Sheet1!B1', text: 'Correct?' }])
    const client = actionClient((name, body) => boss.send(name, body))
    const comments = async (id: string) => good(await client.act('fetch', { id, what: 'comments' })).comments ?? []
    const [root] = await comments(id)
    if (root === undefined) throw new Error('No root comment')
    await boss.edit(id, [
      { edit: 'insertRows', before: 'Sheet1!1', count: 1 },
      { edit: 'insertColumns', before: 'Sheet1!A', count: 1 },
    ])
    await mia.edit(id, [
      { edit: 'replyToComment', comment: root.id, text: 'Yes' },
      { edit: 'resolveComment', comment: root.id },
    ])
    const copy = await importCopy(boss, id, 'xlsx', await given(boss, id), acme.shared)
    for (const file of [id, copy]) {
      const all = await comments(file)
      expect(all.map((c) => [c.text, c.place, c.by, c.open])).toEqual([
        ['Correct?', 'Sheet1!C2', 'boss', false],
        ['Yes', 'Sheet1!C2', 'mia', false],
      ])
      expect(all[1]?.replyTo).toBe(all[0]?.id)
    }
  } finally {
    await files.close()
  }
}, 120000)
