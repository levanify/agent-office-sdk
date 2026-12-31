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
  place: Schema.String,
  text: Schema.String,
  slot: taking({
    name: Schema.String,
    type: Schema.String,
    state: Schema.String,
    optional: Schema.optional(Schema.Boolean),
    fields: Schema.optional(Schema.Array(Schema.String)),
    rows: Schema.optional(Schema.Int),
    dataRevision: Schema.optional(Schema.Int),
  }),
})
async function exercise(surface: 'sdk' | 'http' | 'mcp', access: (origin: string) => Connect) {
  const files = await openFiles()
  try {
    const { acme, mia, boss, office, origin } = files
    const who = await agentOf(mia),
      connect = access(origin),
      client = connect(who)
    const id = idIn(await boss.do('create', { type: 'document', title: 'Invoice', in: acme.shared }))
    const blocks = ['Dear {{client}}, {{note?}}', '{{#items}}', '{{name}}: {{price:number}}', '{{/items}}', 'Regards']
    await boss.edit(id, [{ edit: 'insertBlocks', where: 'end', blocks: blocks.map((paragraph) => ({ paragraph })) }])
    const items = [
      { name: 'Desk', price: 1200 },
      { name: 'Lamp', price: 34.5 },
    ]
    const fill = (values: Extract<DocumentEdit, { readonly edit: 'populate' }>['values'], dataRevision: number) =>
      ({ edit: 'populate', values, dataRevision, requireAll: true }) as const satisfies DocumentEdit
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
      const reply = await connect(actor).act('fetch', { id: file, what: 'object', place: '@slots' })
      return isRefusal(reply) ? reply.refused : Schema.decodeUnknownSync(Schema.Array(listed))(reply.objects)
    }
    const viewer = await agentOf(await joins(office, acme, 'reader', 'viewer')),
      commenter = await agentOf(await joins(office, acme, 'commenter', 'commenter')),
      outsider = await agentOf((await company(office, 'other')).boss),
      reader = await agentOf(mia, true)
    const place = 'document.populate',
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
        JSON.stringify(operation?.schema ?? {}).includes('"dataRevision"'),
      ],
    )
    const slot = (name: string, more: Readonly<Record<string, unknown>> = {}) => ({
      name,
      type: 'text',
      state: 'empty',
      ...more,
    })
    const fields = ['name', 'price']
    check(
      'inspect empty slots',
      [
        { place: 'paragraph 1', text: '{{client}}', slot: slot('client') },
        { place: 'paragraph 1', text: '{{note}}', slot: slot('note', { optional: true }) },
        { place: 'paragraph 2', text: '', slot: slot('items', { type: 'rows', fields }) },
      ],
      await inspect(who),
    )
    const before = await client.act('fetch', { id, what: 'content' })
    const unresolved = await client.act('edit', await ask([fill({ client: 'Ada' }, 1)]))
    check(
      'unresolved slot and place',
      ['invalid', true],
      [outcome(unresolved), /items.*paragraph 2/.test(JSON.stringify(unresolved))],
    )
    const mistyped = await client.act(
      'edit',
      await ask([fill({ client: 'Ada', items: [{ name: 'A', price: 'x' }] }, 1)]),
    )
    check(
      'wrong value type',
      ['invalid', true],
      [outcome(mistyped), /items.*row 1.*price.*number/.test(JSON.stringify(mistyped))],
    )
    check(
      'untouched after refusals',
      good(before).revision,
      good(await client.act('fetch', { id, what: 'content' })).revision,
    )
    const pending = good(client.prepare('edit', await ask([fill({ client: 'Ada', items }, 4)]))),
      sent = good(await pending.send()),
      again = good(await pending.send())
    check('fill once', [true, true], [again.change === sent.change, again.revision === sent.revision])
    const filled = ['Dear Ada, ', 'Desk: 1200', 'Lamp: 34.5', 'Regards']
    check('filled text', filled, await texts())
    const second = good(await client.act('edit', await ask([fill({ client: 'Ada', items }, 4)])))
    check('fill the same data again', filled, await texts())
    const state = [
      { place: 'paragraph 1', text: 'Ada', slot: slot('client', { state: 'filled', dataRevision: 4 }) },
      { place: 'paragraph 1', text: '', slot: slot('note', { state: 'blank', optional: true, dataRevision: 4 }) },
      {
        place: 'paragraph 2',
        text: '',
        slot: slot('items', { type: 'rows', state: 'filled', fields, rows: 2, dataRevision: 4 }),
      },
    ]
    check('inspect filled slots', state, await inspect(who))
    const older = await client.act('edit', await ask([fill({ client: 'Old', items: [] }, 3)]))
    check('older data', ['changed_since', true], [outcome(older), JSON.stringify(older).includes('4')])
    for (const [name, actor] of [
      ['viewer', viewer],
      ['commenter', commenter],
      ['read-only delegation', reader],
    ] as const) {
      if (name !== 'read-only delegation') check(name + ' slots hidden', 'invalid', await inspect(actor))
      const request = await ask([fill({ client: 'Eve', items }, 5)], actor)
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
    const stale = good(client.prepare('edit', await ask([fill({ client: 'Zed', items }, 5)])))
    good(await client.act('edit', await ask([fill({ client: 'Ben', items: items.slice(0, 1) }, 5)])))
    check('stale fill', 'changed_since', outcome(await stale.send()))
    check('fewer rows', ['Dear Ben, ', 'Desk: 1200', 'Regards'], await texts())
    const last = good(await client.act('fetch', { id, what: 'history' })).changes?.[0]?.id ?? ''
    good(await client.act('undo', { of: [last], changeId: who.changeId() }))
    check('undo the last fill', [filled, state], [await texts(), await inspect(who)])
    const copy = await importCopy(boss, id, 'docx', await given(boss, id), acme.shared)
    check('DOCX reopened with its slots', [filled, state], [await texts(copy), await inspect(who, copy)])
    const written = good(await client.act('fetch', { id, what: 'history' })).changes?.filter((c) =>
      [sent.change, second.change].includes(c.id),
    )
    check(
      'attributed once each',
      [2, true],
      [written?.length, written?.every((c) => c.by.toLowerCase().includes('mia'))],
    )
    const revoked = good(client.prepare('edit', await ask([fill({ client: 'Zed', items }, 6)])))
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
    process.stdout.write('TEMPLATE_OBSERVATIONS ' + JSON.stringify(rows) + '\n')
    return rows.map((r) => r.actual)
  } finally {
    await files.close()
  }
}
it('W01 T12 fills a shared template, reports unresolved slots and checks roles through an installed client [cap:DO-56] [cap:CMD-DOCUMENT-POPULATE]', async () => {
  expect(await withInstalledClient(async (connect) => exercise('sdk', () => connect))).toHaveLength(22)
}, 120_000)
it('W01 T12 compares template discovery, filling, access and undo over HTTP and MCP [cap:DO-56] [cap:CMD-DOCUMENT-POPULATE]', async () => {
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
