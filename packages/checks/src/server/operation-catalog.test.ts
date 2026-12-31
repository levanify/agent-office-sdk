import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { openFiles } from './changed-in-office.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, idIn, joins } from './test-office.ts'

const Page = Schema.Struct({
  operations: Schema.Array(
    Schema.Struct({ id: Schema.String, name: Schema.String, role: Schema.String, permission: Schema.String }),
  ),
  next: Schema.optional(Schema.String),
  revision: Schema.Finite,
})
it('U01 T16 discovers edit schemas before creating a file, enforces scope and binds continuation to the file revision', async () => {
  const files = await openFiles(),
    { boss, acme, origin } = files
  try {
    const auth = await agentOf(boss),
      mcp = overMcp(auth, origin),
      http = overHttp(auth, origin).caller
    const client = overHttp(await agentOf(boss, true), origin).caller
    const what = 'capabilities',
      id = idIn(await boss.do('create', { type: 'document', title: 'Brief', in: acme.shared }))
    const schema = await http.do('fetch', { what, id: 'document', place: 'document.setText' })
    expect(schema).toMatchObject({
      revision: 0,
      operations: [
        {
          id: 'document.setText',
          name: 'setText',
          role: 'editor',
          permission: 'requires_file',
          schema: { properties: { tracked: { type: 'boolean' } } },
        },
      ],
    })
    expect(await mcp.do('fetch', { what, id, place: 'rename' })).toMatchObject({
      operations: [
        {
          id: 'document.rename',
          permission: 'allowed',
          schema: { properties: { title: { type: 'string', maxLength: 255 } } },
        },
      ],
    })
    const detail = await mcp.do('fetch', { what, id, place: 'setText' })
    expect(detail).toMatchObject({ operations: [{ id: 'document.setText', permission: 'allowed' }] })
    expect(await client.do('fetch', { what, id, place: 'setText' })).toMatchObject({
      operations: [{ permission: 'denied' }],
    })
    const guest = overMcp(await agentOf(await joins(files.office, acme, 'viewer', 'viewer')), origin)
    expect(await guest.do('fetch', { what, id, place: 'setText' })).toMatchObject({
      operations: [{ permission: 'denied' }],
    })
    const first = Schema.decodeUnknownSync(Page)(await http.do('fetch', { what, id, limit: 2 }))
    expect(first.operations).toHaveLength(2)
    expect(first.next).toBeDefined()
    const next = { what, id, limit: 2, after: first.next }
    const more = Schema.decodeUnknownSync(Page)(await mcp.do('fetch', next))
    expect(new Set([...first.operations, ...more.operations].map((op) => op.id)).size).toBe(4)
    expect(await client.send('fetch', next)).toHaveProperty('refused', 'changed_since')
    await boss.edit(id, [{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'New' }] }])
    expect(await mcp.send('fetch', next)).toHaveProperty('refused', 'changed_since')
    for (const kind of ['spreadsheet', 'document', 'deck']) {
      const all = Schema.decodeUnknownSync(Page)(await mcp.do('fetch', { what, id: kind }))
      expect(all.operations.length).toBeGreaterThan(25)
      expect(all.operations.every((entry) => entry.id === kind + '.' + entry.name)).toBe(true)
    }
    expect(await http.send('fetch', { what, id: 'board' })).toHaveProperty('refused')
    expect(await mcp.send('fetch', { what, id, place: 'deck.addSlide' })).toHaveProperty('refused')
  } finally {
    await files.close()
  }
}, 120_000)
