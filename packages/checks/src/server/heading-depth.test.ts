import { readAs, giving, actions } from '@office/core'
import { expect, it } from 'vitest'
import { Result, Schema } from 'effect'
import { openFiles } from './changed-in-office.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, good, idIn } from './test-office.ts'

it('W02 T16 checks integer depths one through nine in a complete document response [cap:ACTION-FETCH] [cap:DO-16]', () => {
  const reply = {
    id: 'doc',
    type: 'document',
    what: 'outline',
    revision: 1,
    request: 'req',
    seen: 's',
    generation: 'g',
  }
  expect(Result.isSuccess(readAs(actions.fetch.reply, { ...reply, outline: [{ place: 'A', title: 'Heading' }] }))).toBe(
    true,
  )
  const accepts = (depth: number) =>
    Result.isSuccess(readAs(actions.fetch.reply, { ...reply, outline: [{ place: 'A', title: 'Heading', depth }] }))
  expect([0, 1, 2.5, 9, 10].map(accepts)).toEqual([false, true, false, true, false])
})

it('W02 T16 returns the same parent through skipped heading levels over HTTP and MCP [cap:DO-16] [cap:ACTION-FETCH]', async () => {
  const files = await openFiles()
  try {
    const { boss, origin } = files,
      auth = await agentOf(boss)
    const id = idIn(await boss.do('create', { type: 'document', title: 'Heading levels' }))
    const saved = await boss.edit(id, [
      {
        edit: 'insertBlocks',
        where: 'end',
        blocks: [
          { paragraph: 'Scope', named: 'Heading 1' },
          { paragraph: 'Detail', named: 'Heading 3' },
        ],
      },
    ])
    const heading = giving({
      id: Schema.String.check(Schema.isMinLength(1)),
      depth: Schema.Int,
      parent: Schema.optional(Schema.String),
    })
    const metadata = giving({
      place: Schema.String,
      depth: Schema.optional(Schema.Never),
      parent: Schema.optional(Schema.Never),
    })
    const schema = Schema.Tuple([heading, heading, metadata, metadata])
    for (const client of [overHttp(auth, origin).caller, overMcp(auth, origin)]) {
      const reply = await client.send('fetch', { id, what: 'outline' })
      expect(reply).toMatchObject({ revision: saved['revision'] })
      const outline = Schema.decodeUnknownSync(schema)(good(reply)['outline'])
      expect(outline.map((entry) => [entry.depth, entry.parent])).toEqual([
        [1, undefined],
        [3, outline[0].id],
        [undefined, undefined],
        [undefined, undefined],
      ])
      expect(outline.slice(2)).toMatchObject([{ place: 'section 1' }, { place: 'Document' }])
    }
  } finally {
    await files.close()
  }
})
