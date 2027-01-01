import { readAs, actions } from '@office/core'
import { joinedTypes, pdfPages } from '@office/server'
import { expect, it } from 'vitest'
import { Result, Schema } from 'effect'
import { agentOf, company, makePlace, openOffice } from './test-office.ts'
import { askMcp } from './over-mcp.ts'

const tools = Schema.Struct({
  result: Schema.Struct({
    tools: Schema.Array(
      Schema.Struct({ name: Schema.String, description: Schema.String, inputSchema: Schema.Unknown }),
    ),
  }),
})
it('T16 scopes heading session discovery to installed document providers and writing credentials [cap:ACTION-SESSION] [cap:DO-14]', async () => {
  const defaults = await joinedTypes(new URL('../../../draw/fonts/', import.meta.url))
  const documents = defaults.filter((type) => type.name === 'document')
  expect(documents).toHaveLength(1)
  for (const [types, doc, pdf, deck] of [
    [documents, true, false, false],
    [[pdfPages()], false, true, false],
    [[...documents, pdfPages()], true, true, false],
    [defaults, true, false, true],
    [[...defaults, pdfPages()], true, true, true],
  ] as const) {
    const place = await makePlace(),
      office = openOffice(place, { types })
    try {
      const { port } = await office.listen({ port: 0 })
      const { boss } = await company(office, 'outline')
      const list = async (readOnly: boolean) => {
        const who = await agentOf(boss, readOnly)
        const reply = await askMcp('http://127.0.0.1:' + port, who.key, 'tools/list')
        return Schema.decodeUnknownSync(tools)(reply.json).result.tools.filter((t) => t.name === 'session')
      }
      expect(await list(true)).toEqual([])
      const available = await list(false)
      expect(available).toHaveLength(1)
      const [session] = available
      const shape = JSON.stringify(session?.inputSchema)
      expect(shape.includes('document.collapse')).toBe(doc)
      expect(session?.description.includes('document.collapse')).toBe(doc)
      expect(shape.includes('pdf.navigate')).toBe(pdf)
      expect(shape.includes('allowControl')).toBe(deck)
    } finally {
      await office.close()
      await place.drop()
    }
  }
}, 180_000)
it('T12 validates the revision and sequence of a heading fold [cap:ACTION-SESSION] [cap:DO-14]', () => {
  const accepts = (command: unknown) =>
    Result.isSuccess(readAs(actions.session.input, { id: 'a_1', changeId: 'g1-start', command }))
  const action = 'document.collapse'
  expect(accepts({ action, step: 'start', revision: 1 })).toBe(true)
  const set = { action, step: 'set', session: 's_1', sequence: 1, revision: 1, headingId: 'k_one', expanded: false }
  expect(accepts(set)).toBe(true)
  for (const input of [
    { sequence: 0 },
    { sequence: undefined },
    { revision: -1 },
    { revision: undefined },
    { headingId: '' },
    { expanded: 'false' },
    { headingId: 'k_1/d1' },
  ])
    expect(accepts({ ...set, ...input })).toBe(false)
})
