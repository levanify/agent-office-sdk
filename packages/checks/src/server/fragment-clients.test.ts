import { taking, actionClient, isRefusal, type OfficeActionClient } from '@office/core'
import type { DocumentEdit } from '@office/doc'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { given, importCopy, openFiles } from './changed-in-office.ts'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { askMcp, overMcp } from './over-mcp.ts'
import { agentOf, company, whomOf, good, idIn, joins, type Caller } from './test-office.ts'

type Connect = (who: Caller) => OfficeActionClient
const listed = Schema.Struct({
  text: Schema.String,
  fragment: taking({ name: Schema.String, parameters: Schema.Array(Schema.String), blocks: Schema.Int }),
})
async function exercise(surface: 'sdk' | 'http' | 'mcp', access: (origin: string) => Connect) {
  const files = await openFiles()
  try {
    const { acme, mia, boss, office, origin } = files
    const who = await agentOf(mia),
      connect = access(origin),
      client = connect(who)
    const id = idIn(await boss.do('create', { type: 'document', title: 'Letters', in: acme.shared }))
    await boss.edit(id, [
      { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Dear {{client}},' }, { paragraph: 'Thanks.' }] },
    ])
    const edit = 'buildingBlock',
      library = 'Greeting'
    const save = { edit, library, blocks: ['paragraph 1'] } as const satisfies DocumentEdit
    const insert = (name: string) =>
      ({ edit, library, where: 'end', parameters: { client: name } }) as const satisfies DocumentEdit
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
    const texts = async (file = id) =>
      good(await client.act('fetch', { id: file, what: 'content' })).text?.map((entry) => entry.text)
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
    const inspect = async (actor: Caller, file = id) => {
      const reply = await connect(actor).act('fetch', { id: file, what: 'object', place: '@fragments' })
      return isRefusal(reply) ? reply.refused : Schema.decodeUnknownSync(Schema.Array(listed))(reply.objects)
    }
    const viewer = await agentOf(await joins(office, acme, 'reader', 'viewer')),
      commenter = await agentOf(await joins(office, acme, 'commenter', 'commenter')),
      outsider = await agentOf((await company(office, 'other')).boss),
      reader = await agentOf(mia, true)
    const place = 'document.buildingBlock',
      query = { id, what: 'capabilities', place } as const,
      capabilities = await client.act('fetch', query)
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
        JSON.stringify(operation?.schema ?? {}).includes('"parameters"'),
      ],
    )
    check('empty library', [], await inspect(who))
    const pending = good(client.prepare('edit', await ask([save]))),
      sent = good(await pending.send()),
      again = good(await pending.send())
    check('save once', [true, true], [again.change === sent.change, again.revision === sent.revision])
    const greeting = { text: 'Dear {{client}},', fragment: { name: library, parameters: ['client'], blocks: 1 } }
    check('inspect the library', [greeting], await inspect(who))
    for (const [name, actor] of [
      ['viewer', viewer],
      ['commenter', commenter],
      ['read-only delegation', reader],
    ] as const) {
      if (name !== 'read-only delegation') check(name + ' library hidden', 'invalid', await inspect(actor))
      const request = await ask([insert('Eve')], actor)
      if (name === 'read-only delegation' && surface === 'mcp') {
        const response = await askMcp(origin, actor.key, 'tools/call', { name: 'edit', arguments: request })
        const denied = Schema.decodeUnknownSync(
          Schema.Struct({ error: Schema.Struct({ code: Schema.Int, message: Schema.String }) }),
        )(response.json)
        expect(denied.error.message).toContain('There is no tool called edit')
        check(name + ' denied', true, denied.error.code === -32602)
      } else {
        const reply = outcome(await connect(actor).act('edit', request))
        check(name + ' denied', true, reply === 'not_allowed')
      }
    }
    check('different tenant', 'not_found', await inspect(outsider))
    const one = good(await client.act('edit', await ask([insert('Ada')])))
    const two = good(await client.act('edit', await ask([insert('Ben')])))
    check('two copies', ['Dear {{client}},', 'Thanks.', 'Dear Ada,', 'Dear Ben,'], await texts())
    const missing = await client.act('edit', await ask([insert('Zed'), { edit, library, where: 'end' }]))
    check('missing parameter', ['invalid', true], [outcome(missing), JSON.stringify(missing).includes('client')])
    check('untouched after refusal', two.revision, good(await client.act('fetch', { id, what: 'content' })).revision)
    const stale = good(client.prepare('edit', await ask([insert('Zed')])))
    good(await client.act('edit', await ask([{ edit, library, blocks: ['paragraph 2'], replace: true }])))
    check('fragment changed since', 'changed_since', outcome(await stale.send()))
    check(
      'replaced in the library only',
      [[{ text: 'Thanks.', fragment: { name: library, parameters: [], blocks: 1 } }], 'Dear Ada,'],
      [await inspect(who), (await texts())?.[2]],
    )
    good(await client.act('undo', { of: [idIn(one, 'change')], changeId: who.changeId() }))
    check('undo one copy', ['Dear {{client}},', 'Thanks.', 'Dear Ben,'], await texts())
    const copy = await importCopy(boss, id, 'docx', await given(boss, id), acme.shared)
    check('DOCX reopened with the library', await inspect(who), await inspect(who, copy))
    good(await client.act('edit', await ask([{ edit, library, remove: true }])))
    check('remove', [], await inspect(who))
    const history = good(await client.act('fetch', { id, what: 'history' })),
      written = history.changes?.filter((item) => item.id === sent.change)
    check('attributed once', [1, true], [written?.length, written?.[0]?.by.toLowerCase().includes('mia')])
    const revoked = good(client.prepare('edit', await ask([save])))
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
    process.stdout.write('FRAGMENT_OBSERVATIONS ' + JSON.stringify(rows) + '\n')
    return rows.map((r) => r.actual)
  } finally {
    await files.close()
  }
}
it('W01 T12 checks a shared fragment library, its roles and stale changes through an installed client [cap:DO-53] [cap:CMD-DOCUMENT-BUILDING-BLOCK]', async () => {
  expect(await withInstalledClient(async (connect) => exercise('sdk', () => connect))).toHaveLength(20)
}, 120_000)
it('W01 T12 compares fragment discovery, copies, access and undo over HTTP and MCP [cap:DO-53] [cap:CMD-DOCUMENT-BUILDING-BLOCK]', async () => {
  const http = await exercise(
    'http',
    (origin) => (who) => actionClient((name, body) => overHttp(who, origin).caller.send(name, body)),
  )
  const mcp = await exercise(
    'mcp',
    (origin) => (who) => actionClient((name, body) => overMcp(who, origin).send(name, body)),
  )
  expect(mcp).toEqual(http)
}, 120_000)
