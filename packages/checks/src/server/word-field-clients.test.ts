import { taking, actionClient, isRefusal, type OfficeActionClient } from '@office/core'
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
    const id = idIn(await boss.do('create', { type: 'document', title: 'Fields', in: acme.shared }))
    await boss.edit(id, [
      { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Sales.' }, { paragraph: 'Costs.' }] },
    ])
    const edit = 'updateWordFields'
    const insert = { edit, at: 'paragraph 1', insertDate: 'yyyy-MM-dd' } as const satisfies DocumentEdit
    const refresh = { edit, instructions: ['DATE'], updatePolicy: 'requireAll' } as const satisfies DocumentEdit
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
    const place = 'document.updateWordFields'
    const query = { id, what: 'capabilities', place } as const
    const capabilities = await client.act('fetch', query)
    expect(capabilities).not.toHaveProperty('refused')
    const [operation] = good(capabilities).operations ?? []
    check(
      'discover',
      [place, 'editor', 'allowed', 'denied', true],
      [
        operation?.id,
        operation?.role,
        operation?.permission,
        good(await connect(viewer).act('fetch', query)).operations?.[0]?.permission,
        JSON.stringify(operation?.schema ?? {}).includes('"insertDate"'),
      ],
    )
    check('different tenant', 'not_found', outcome(await connect(outsider).act('fetch', { id, what: 'content' })))
    const initial = await ask([insert])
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
    const date = before.text?.[0]?.text.slice(6) ?? ''
    check('inserted one UTC date', [true, 'Costs.'], [/^\d{4}-\d{2}-\d{2}$/.test(date), before.text?.[1]?.text])
    const answer = Schema.Struct({
      wordFields: Schema.optional(
        Schema.Array(taking({ code: Schema.String, state: Schema.String, cached: Schema.String })),
      ),
    })
    const inspect = async (actor: Caller, file = id) =>
      Schema.decodeUnknownSync(answer)(
        good(await connect(actor).act('fetch', { id: file, what: 'object', place: 'paragraph 1' })).objects?.[0],
      ).wordFields
    const expected = [{ code: 'DATE \\@ "yyyy-MM-dd"', cached: date, state: 'time-dependent' }]
    const field = await inspect(who)
    expect(field).toEqual(expected)
    check(
      'field instruction',
      ['DATE \\@ "yyyy-MM-dd"', 'time-dependent', true],
      [field?.[0]?.code, field?.[0]?.state, field?.[0]?.cached === date],
    )
    for (const actor of [viewer, commenter]) {
      check(
        actor === viewer ? 'viewer cache hidden' : 'commenter cache hidden',
        true,
        (await inspect(actor)) === undefined,
      )
      check(
        actor === viewer ? 'viewer denied' : 'commenter denied',
        'not_allowed',
        outcome(await connect(actor).act('edit', await ask([refresh], actor))),
      )
    }
    const limited = await ask([insert], reader)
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
    check(
      'mixed modes refused',
      'invalid',
      outcome(await client.act('edit', await ask([{ ...insert, updatePolicy: 'supported' }]))),
    )
    check(
      'atomic missing paragraph',
      'invalid',
      outcome(await client.act('edit', await ask([insert, { ...insert, at: 'paragraph 300' }]))),
    )
    check('untouched after refusal', true, (await read()).revision === sent.revision)
    const copy = await importCopy(boss, id, 'docx', await given(boss, id), acme.shared)
    const copied = await inspect(who, copy)
    expect(copied).toEqual(expected)
    check('DOCX reopened with cached date', true, copied?.[0]?.cached === date)
    const stale = good(client.prepare('edit', await ask([insert])))
    const second = good(await client.act('edit', await ask([insert])))
    check('two dates', true, (await inspect(who))?.length === 2)
    check('stale insertion', 'changed_since', outcome(await stale.send()))
    good(await client.act('undo', { of: [idIn(second, 'change')], changeId: who.changeId() }))
    check('undo returns one date', true, (await read()).text?.[0]?.text === 'Sales.' + date)
    check('refresh DATE', 'ok', outcome(await client.act('edit', await ask([refresh]))))
    const refreshed = await inspect(who)
    const current = (await read()).text?.[0]?.text.slice(6)
    expect(current).toMatch(/^\d{4}-\d{2}-\d{2}$/)
    expect(refreshed).toEqual([{ ...expected[0], cached: current }])
    check('one date after refresh', [1, true], [refreshed?.length, refreshed?.[0]?.cached === current])
    const history = good(await client.act('fetch', { id, what: 'history' }))
    const written = history.changes?.filter((item) => item.id === change)
    check(
      'attributed once',
      [1, true, true],
      [written?.length, written?.[0]?.request === sent.request, written?.[0]?.by.toLowerCase().includes('mia')],
    )
    const revoked = good(client.prepare('edit', await ask([insert])))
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
    process.stdout.write('WORD_FIELD_OBSERVATIONS ' + JSON.stringify(rows) + '\n')
    return rows.map((r) => r.actual)
  } finally {
    await files.close()
  }
}
it('W09 T12 checks live Word field changes and refusals through an installed client [cap:DO-51] [cap:CMD-DOCUMENT-UPDATE-WORD-FIELDS]', async () => {
  expect(await withInstalledClient(async (connect) => exercise('sdk', () => connect))).toHaveLength(21)
}, 120000)
it('W09 T12 compares Word field discovery, edits, access and undo over HTTP and MCP [cap:DO-51] [cap:CMD-DOCUMENT-UPDATE-WORD-FIELDS]', async () => {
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
