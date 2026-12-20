import { actions } from '@office/core'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { openFiles } from './changed-in-office.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, good, idIn } from './test-office.ts'

it('W02 T16 checks integer depths one through nine in a complete document response [cap:ACTION-FETCH] [cap:DO-16]', () => {
  const reply = { id: 'doc', type: 'document', what: 'outline', revision: 1, request: 'req', seen: 's', generation: 'g' }
  expect(actions.fetch.reply.safeParse({ ...reply, outline: [{ place: 'A', title: 'Heading' }] }).success).toBe(true)
  const accepts = (depth: number) => actions.fetch.reply.safeParse({ ...reply, outline: [{ place: 'A', title: 'Heading', depth }] }).success
  expect([0, 1, 2.5, 9, 10].map(accepts)).toEqual([false, true, false, true, false])
})

it('W02 T16 returns the same parent through skipped heading levels over HTTP and MCP [cap:DO-16] [cap:ACTION-FETCH]', async () => {
  const files = await openFiles()
  try {
    const { boss, origin } = files, auth = await agentOf(boss)
    const id = idIn(await boss.do('create', { type: 'document', title: 'Heading levels' }))
    const saved = await boss.edit(id, [{ edit: 'insertBlocks', where: 'end', blocks: [
      { paragraph: 'Scope', named: 'Heading 1' }, { paragraph: 'Detail', named: 'Heading 3' },
    ] }])
    const heading = z.looseObject({ id: z.string().min(1), depth: z.int(), parent: z.string().optional() })
    const metadata = z.looseObject({ place: z.string(), depth: z.never().optional(), parent: z.never().optional() })
    const schema = z.tuple([heading, heading, metadata, metadata])
    for (const client of [overHttp(auth, origin).caller, overMcp(auth, origin)]) {
      const reply = await client.send('fetch', { id, what: 'outline' })
      expect(reply).toMatchObject({ revision: saved['revision'] })
      const outline = schema.parse(good(reply)['outline'])
      expect(outline.map((entry) => [entry.depth, entry.parent])).toEqual([[1, undefined], [3, outline[0].id], [undefined, undefined], [undefined, undefined]])
      expect(outline.slice(2)).toMatchObject([{ place: 'section 1' }, { place: 'Document' }])
    }
  } finally { await files.close() }
})
