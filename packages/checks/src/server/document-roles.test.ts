import { actionClient, isRefusal, type OfficeActionClient } from '@office/core'
import { readDocument, type DocumentEdit } from '@office/doc'
import { expect, it } from 'vitest'
import { given, openFiles } from './changed-in-office.ts'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, emailOf, good, idIn, joins, numberIn, type Caller } from './test-office.ts'

type Connect = (who: Caller) => OfficeActionClient
async function roles(surface: 'sdk' | 'http' | 'mcp', access: (origin: string) => Connect) {
  const files = await openFiles()
  try {
    const { office, boss, mia, acme, origin } = files
    const connect = access(origin)
    const id = idIn(await boss.do('create', { type: 'document', title: 'Interview', in: acme.shared }))
    const reviewer = await agentOf(await joins(office, acme, 'reviewer', 'commenter'))
    const reader = await joins(office, acme, 'reader', 'viewer')
    const watcher = await agentOf(reader)
    const author = await agentOf(mia)
    const viewer = connect(watcher),
      commenter = connect(reviewer),
      editor = connect(author)
    const foreign = connect(await agentOf((await company(office, 'foreign')).boss))
    const rows: {
      readonly surface: string
      readonly operation: string
      readonly expected: unknown
      readonly actual: unknown
    }[] = []
    function check(operation: string, expected: unknown, actual: unknown) {
      expect(actual).toEqual(expected)
      rows.push({ surface, operation, expected, actual })
    }
    const rejected = (label: string, reply: unknown, reason = 'not_allowed') => {
      check(label, reason, isRefusal(reply) ? reply.refused : 'accepted')
    }
    const revision = async () => numberIn(await boss.read(id, { what: 'outline' }))
    const paragraph = {
      edit: 'insertBlocks',
      where: 'end',
      blocks: [{ paragraph: 'Public answer' }],
    } satisfies DocumentEdit
    const note = { edit: 'addComment', at: 'paragraph 1', text: 'Private question' } satisfies DocumentEdit
    const looked = async (who: Caller, client: OfficeActionClient) => {
      const view = good(await client.act('fetch', { id, what: 'outline' }))
      return { id, request: view.request, seen: [view.seen], baseRevision: view.revision, changeId: who.changeId() }
    }
    const ask = async (who: Caller, client: OfficeActionClient, edits: readonly DocumentEdit[]) => ({
      ...(await looked(who, client)),
      edits: [...edits],
    })
    await boss.edit(id, [paragraph])
    const baseRevision = await revision()
    const query = { id, what: 'comments' } as const
    check(
      'viewer reads text',
      true,
      JSON.stringify(good(await viewer.act('fetch', { id, what: 'content' }))).includes('Public answer'),
    )
    rejected('viewer comments', await viewer.act('fetch', query))
    rejected('foreign document', await foreign.act('fetch', query), 'not_found')
    for (const [label, edits] of [
      ['comment', [note]],
      ['content', [paragraph]],
    ] as const) {
      rejected('viewer cannot write ' + label, await viewer.act('edit', await ask(watcher, viewer, edits)))
    }
    rejected(
      'viewer cannot draft',
      await viewer.act('edit', { ...(await ask(watcher, viewer, [paragraph])), draft: 'new' }),
    )
    rejected('mixed roles', await commenter.act('edit', await ask(reviewer, commenter, [note, paragraph])))
    check('atomic refusal', baseRevision, await revision())
    const post = good(commenter.prepare('edit', await ask(reviewer, commenter, [note])))
    const first = good(await post.send())
    check('accepted comment', 'done', first.status)
    check('retry', true, idIn(first, 'change') === idIn(good(await post.send()), 'change'))
    const comments = async () => good(await commenter.act('fetch', query)).comments?.map((c) => [c.place, c.by, c.text])
    check('one anchored note', [['paragraph 1', 'reviewer', 'Private question']], await comments())
    const edit = good(
      await editor.act(
        'edit',
        await ask(author, editor, [{ ...paragraph, where: 'start', blocks: [{ paragraph: 'Opening' }] }]),
      ),
    )
    check('editor writes', 'done', edit.status)
    check('anchor follows paragraph', [['paragraph 2', 'reviewer', 'Private question']], await comments())
    const current = await revision()
    const draft = idIn(
      good(await editor.act('edit', { ...(await ask(author, editor, [paragraph])), draft: 'new' })),
      'draft',
    )
    const delayed = good(commenter.prepare('edit', await ask(reviewer, commenter, [note])))
    const remove = async (name: string) =>
      good(
        await boss.approve(
          await boss.do('share', { id: acme.shared, change: { kind: 'remove', from: emailOf(acme, name) } }),
        ),
      )
    await remove('reviewer')
    rejected('revoked read', await commenter.act('fetch', query), 'not_found')
    rejected('delayed post', await delayed.send(), 'not_found')
    rejected('revoked retry', await post.send(), 'not_found')
    rejected(
      'revoked undo',
      await commenter.act('undo', { of: [idIn(first, 'change')], changeId: reviewer.changeId() }),
      'not_found',
    )
    await remove('mia')
    rejected('revoked draft', await editor.act('fetch', { id, what: 'content', draft }), 'not_found')
    rejected(
      'revoked merge',
      await editor.act('merge', { id, draft, baseRevision: current, changeId: author.changeId() }),
      'not_found',
    )
    check('unchanged after removal', current, await revision())
    const reopened = readDocument(await given(boss, id), 'Interview').doc
    check('owner saved comments', 1, reopened.margin.comments.length)
    check('viewer download', 0, readDocument(await given(reader, id), 'Interview').doc.margin.comments.length)
    process.stdout.write('DOCUMENT_ROLES ' + JSON.stringify(rows) + '\n')
    return rows.map((row) => row.actual)
  } finally {
    await files.close()
  }
}
it('P05 P10 keeps document comments anchored and withdraws draft access with the installed SDK [cap:DO-64]', async () => {
  expect(await withInstalledClient(async (connect) => roles('sdk', () => connect))).toHaveLength(22)
}, 120000)
it('P05 P10 enforces revoked document roles over HTTP and MCP even for prepared calls [cap:DO-64]', async () => {
  const http = await roles(
    'http',
    (origin) => (who) => actionClient((name, body) => overHttp(who, origin).caller.send(name, body)),
  )
  const mcp = await roles(
    'mcp',
    (origin) => (who) => actionClient((name, body) => overMcp(who, origin).send(name, body)),
  )
  expect(mcp).toEqual(http)
}, 120000)
