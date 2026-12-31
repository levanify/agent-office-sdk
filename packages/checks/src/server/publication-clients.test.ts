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
    const id = idIn(await boss.do('create', { type: 'document', title: 'Sources', in: acme.shared }))
    await boss.edit(id, [
      { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Sales.' }, { paragraph: 'Costs.' }] },
    ])
    const edit = 'setBibliographySource'
    const report = {
      key: 'report',
      author: 'K. Lee',
      title: 'Results',
      year: 2026,
      style: 'author-year',
      url: 'https://example.org/report',
    } as const
    const audit = { key: 'audit', author: 'A. Ng', title: 'Audit', year: 2025, style: 'key' } as const
    const remove = { edit, key: 'report', remove: true } as const satisfies DocumentEdit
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
    const place = 'document.setBibliographySource'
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
    const initial = await ask([
      { edit, ...report, citeAt: ['paragraph 1', 'paragraph 2'] },
      { edit, ...audit, citeAt: ['paragraph 1'] },
    ])
    good(await client.act('edit', initial))
    const before = await read()
    check(
      'source keys',
      [['report', 'audit'], ['report']],
      before.text?.slice(0, 2).map((t) => t.citations),
    )
    check(
      'publication records',
      [report, audit],
      before.text?.flatMap((t) => t.publications ?? []),
    )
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
    check('paragraph inspection', ['report', 'audit'], (await inspect('paragraph 1'))?.citations)
    check('publication inspection', [report], (await inspect('paragraph 4'))?.publications)
    const mixed = await ask([remove])
    check(
      'mixed input',
      'invalid',
      outcome(await client.act('edit', { ...mixed, edits: [{ ...remove, title: 'Mix' }] })),
    )
    check(
      'atomic missing source',
      'invalid',
      outcome(await client.act('edit', await ask([remove, { ...remove, key: 'missing' }]))),
    )
    check('unchanged after refusals', true, (await read()).revision === before.revision)
    const stale = good(client.prepare('edit', await ask([remove])))
    const revised = { ...report, author: 'B. Chan', title: 'Final' }
    await boss.edit(id, [{ edit, ...revised }])
    check('stale removal', 'changed_since', outcome(await stale.send()))
    const updated = await read()
    check(
      'updated markers',
      ['Sales. (B. Chan, 2026) [audit]', 'Costs. (B. Chan, 2026)'],
      updated.text?.slice(0, 2).map((t) => t.text),
    )
    const copy = await importCopy(boss, id, 'docx', await given(boss, id), acme.shared)
    check(
      'DOCX reopen',
      [revised, audit],
      (await read(copy)).text?.flatMap((t) => t.publications ?? []),
    )
    const pending = good(client.prepare('edit', await ask([remove])))
    const sent = good(await pending.send()),
      again = good(await pending.send()),
      change = idIn(sent, 'change')
    check(
      'retry once',
      [true, true, true],
      [again.change === change, sent.revision === updated.revision + 1, again.revision === sent.revision],
    )
    const after = await read()
    check(
      'remaining words',
      ['Sales. [audit]', 'Costs.', 'References', '[audit] A. Ng (2025). Audit'],
      after.text?.map((t) => t.text),
    )
    check(
      'remaining records',
      [audit],
      after.text?.flatMap((t) => t.publications ?? []),
    )
    const history = good(await client.act('fetch', { id, what: 'history' }))
    const written = history.changes?.filter((item) => item.id === change)
    check(
      'attributed once',
      [1, true, true],
      [written?.length, written?.[0]?.request === sent.request, written?.[0]?.by.toLowerCase().includes('mia')],
    )
    good(await client.act('undo', { of: [change], changeId: who.changeId() }))
    const restored = await read()
    check(
      'undo restores records',
      [revised, audit],
      restored.text?.flatMap((t) => t.publications ?? []),
    )
    check(
      'undo restores citations',
      [['report', 'audit'], ['report']],
      restored.text?.slice(0, 2).map((t) => t.citations),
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
    process.stdout.write('PUBLICATION_OBSERVATIONS ' + JSON.stringify(rows) + '\n')
    return rows.map((r) => r.actual)
  } finally {
    await files.close()
  }
}
it('W01 T12 checks live publication changes and refusals through an installed client [cap:DO-49] [cap:CMD-DOCUMENT-SET-BIBLIOGRAPHY-SOURCE]', async () => {
  expect(await withInstalledClient(async (connect) => exercise('sdk', () => connect))).toHaveLength(22)
}, 120000)
it('W01 T12 compares publication discovery, edits, access and undo over HTTP and MCP [cap:DO-49] [cap:CMD-DOCUMENT-SET-BIBLIOGRAPHY-SOURCE]', async () => {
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
