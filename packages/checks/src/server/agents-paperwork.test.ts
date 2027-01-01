import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { Schema } from 'effect'
import { giving } from '@office/core'
import { realOffice, type RealOffice } from '../access/office-with-real-files.ts'
import { askMcp, overMcp } from './over-mcp.ts'
import { agentOf, company, good, idIn, numberIn, saying, type Caller, type Company } from './test-office.ts'

const cells = (at: string, value: unknown) => [{ edit: 'setCells', at: `Sheet1!${at}`, values: [[value]] }],
  Shown = Schema.Struct({ cells: Schema.Array(Schema.Array(giving({ value: Schema.Unknown }))) }),
  Tools = Schema.Struct({
    result: Schema.Struct({
      tools: Schema.Array(
        Schema.Struct({
          name: Schema.String,
          description: Schema.String,
          inputSchema: Schema.Struct({
            properties: Schema.Record(Schema.String, Schema.Unknown),
            required: Schema.optional(Schema.Array(Schema.String)),
          }),
        }),
      ),
    }),
  })
describe('an agent that hands back only what it has seen', () => {
  let its: RealOffice, acme: Company, agent: Caller, key: string
  beforeAll(async () => {
    its = await realOffice()
    acme = await company(its.office, 'acme')
    const signedIn = await agentOf(acme.boss)
    key = signedIn.key
    agent = overMcp(signedIn, its.origin)
  }, 600_000)
  afterAll(async () => {
    await its.close()
  })
  const makes = async (title: string) =>
      good(await agent.send('create', { type: 'spreadsheet', title, in: acme.shared })),
    valueIn = async (id: string, at: string) =>
      Schema.decodeUnknownSync(Shown)(await agent.send('fetch', { id, what: 'content', place: `Sheet1!${at}` }))
        .cells[0]?.[0]?.value

  it('T21 reads and edits a file, one call after the other, as one request', async () => {
    const made = await makes('Budget'),
      id = idIn(made)
    const read = good(
        await agent.send('fetch', { id, what: 'content', place: 'Sheet1!A1:B2', seen: [idIn(made, 'seen')] }),
      ),
      first = good(
        await agent.send('edit', {
          id,
          baseRevision: numberIn(read),
          seen: [idIn(read, 'seen')],
          edits: cells('A1', 1),
        }),
      ),
      look = good(await agent.send('fetch', { id, what: 'edits', seen: [idIn(first, 'seen')] })),
      second = good(
        await agent.send('edit', {
          id,
          baseRevision: numberIn(first),
          seen: [idIn(look, 'seen')],
          edits: cells('A1', 2),
        }),
      )
    expect(new Set([made, read, first, look, second].map((reply) => idIn(reply, 'request'))).size).toBe(1)
    expect(await valueIn(id, 'A1')).toBe(2)
  }, 60_000)
  it('A07 does the very same call once, and the same edit again after its reply', async () => {
    const id = idIn(await makes('Rows')),
      read = good(await agent.send('fetch', { id, what: 'content' })),
      call = {
        id,
        baseRevision: numberIn(read),
        seen: [idIn(read, 'seen')],
        edits: [{ edit: 'insertRows', before: 'Sheet1!1', count: 1 }],
      },
      first = good(await agent.send('edit', call)),
      again = good(await agent.send('edit', call))
    expect([idIn(again, 'change'), numberIn(again)]).toEqual([idIn(first, 'change'), numberIn(first)])
    const next = good(await agent.send('edit', { ...call, baseRevision: numberIn(first), seen: [idIn(again, 'seen')] }))
    expect(numberIn(next)).toBe(numberIn(first) + 1)
  }, 60_000)
  it('A07 makes a new file each time that it is asked for one', async () => {
    expect(idIn(await makes('Trip'))).not.toBe(idIn(await makes('Trip')))
  }, 60_000)
  it('T16 asks a person once, however often the agent asks, and tells the answer by the address', async () => {
    const made = await makes('Old plan'),
      wish = { id: idIn(made) },
      first = good(await agent.send('delete', { ...wish, seen: [idIn(made, 'seen')] })),
      again = good(await agent.send('delete', { ...wish, seen: [idIn(first, 'seen')] })),
      third = good(await agent.send('delete', { ...wish, seen: [idIn(first, 'seen')] }))
    expect(first).toMatchObject({ status: 'waiting_for_approval' })
    expect([idIn(again, 'approvalUrl'), idIn(third, 'approvalUrl')]).toEqual(Array(2).fill(idIn(first, 'approvalUrl')))
    good(await acme.boss.approve(first))
    expect(await agent.send('fetch', { id: idIn(first, 'approvalUrl') })).toMatchObject({ approval: 'approved' })
    expect(good(await agent.send('search', { query: 'Old plan' }))['results']).toEqual([])
  }, 60_000)
  it('T03 still refuses to write over what somebody else changed since', async () => {
    const id = idIn(await makes('Shared')),
      read = good(await agent.send('fetch', { id, what: 'content', place: 'Sheet1!A1' }))
    await acme.boss.edit(id, cells('A1', 5))
    expect(
      await agent.send('edit', { id, baseRevision: numberIn(read), seen: [idIn(read, 'seen')], edits: cells('A1', 6) }),
    ).toMatchObject({ refused: 'changed_since', message: saying('changed since you read it') })
  }, 60_000)
  it('T21 lets an agent call side by side, when it hands back what each reply showed', async () => {
    const id = idIn(await makes('Side by side')),
      look = good(await agent.send('fetch', { id, what: 'content', place: 'Sheet1!A1:B2' })),
      from = { id, seen: [idIn(look, 'seen')] },
      edit = good(await agent.send('edit', { ...from, baseRevision: numberIn(look), edits: cells('A1', 1) })),
      other = good(await agent.send('fetch', { ...from, what: 'content', place: 'Sheet1!A1:B2' })),
      seen = [idIn(edit, 'seen'), idIn(other, 'seen')]
    good(await agent.send('edit', { id, seen, baseRevision: numberIn(edit), edits: cells('B1', '=A1*2') }))
    expect(await valueIn(id, 'B1')).toBe(2)
  }, 60_000)
  it('T03 still refuses when two readings side by side disagree, whichever of them is handed back', async () => {
    const id = idIn(await makes('Two answers')),
      look = good(await agent.send('fetch', { id, what: 'outline' })),
      reads = async () =>
        good(await agent.send('fetch', { id, what: 'content', place: 'Sheet1!A1', seen: [idIn(look, 'seen')] }))
    await reads()
    await acme.boss.edit(id, cells('A1', 240))
    const later = await reads()
    expect(
      await agent.send('edit', {
        id,
        baseRevision: numberIn(later),
        seen: [idIn(later, 'seen')],
        edits: cells('B1', 'Nothing yet'),
      }),
    ).toMatchObject({ refused: 'changed_since', message: saying('twice') })
  }, 60_000)
  it('T03 tells an agent that left out a reply how to go on, and that works', async () => {
    const id = idIn(await makes('Left out')),
      look = good(await agent.send('fetch', { id, what: 'outline' })),
      from = { id, seen: [idIn(look, 'seen')] }
    good(await agent.send('fetch', { ...from, what: 'content', place: 'Sheet1!A1:B2' }))
    const edit = good(await agent.send('edit', { ...from, baseRevision: numberIn(look), edits: cells('A1', 1) })),
      wish = { id, baseRevision: numberIn(edit), edits: cells('B1', '=A1*2') },
      again = good(await agent.send('fetch', { ...from, what: 'content', place: 'Sheet1!A1:B2' })),
      fresh = [idIn(again, 'seen')]
    expect(await agent.send('edit', { ...wish, seen: fresh })).toMatchObject({
      refused: 'changed_since',
      message: saying('Read it again, and send the "seen" of that reply both as "seen" and as "reliedOn"'),
    })
    good(await agent.send('edit', { ...wish, seen: fresh, reliedOn: fresh }))
    expect(await valueIn(id, 'B1')).toBe(2)
  }, 60_000)
  it('C02 edits a folder by the ID that it was read by', async () => {
    const folder = good(await agent.send('create', { type: 'folder', title: 'Package', in: acme.shared })),
      file = idIn(await makes('Plan of the package')),
      look = good(await agent.send('fetch', { id: idIn(folder), what: 'edits' })),
      wish = { baseRevision: numberIn(look), seen: [idIn(look, 'seen')] }
    good(
      await agent.send('edit', {
        id: idIn(folder),
        ...wish,
        edits: [{ edit: 'moveItems', ids: [file], in: idIn(folder) }],
      }),
    )
    expect(good(await agent.send('fetch', { id: idIn(folder), what: 'items' }))['items']).toMatchObject([{ id: file }])
    expect(
      await agent.send('edit', {
        id: 'f_nobodyHasThisFolder000',
        ...wish,
        edits: [{ edit: 'addFolder', name: 'New' }],
      }),
    ).toMatchObject({ refused: 'not_found' })
  }, 60_000)
  it('C05 asks agents for an ID only to make a file, and then makes it once', async () => {
    const { tools } = Schema.decodeUnknownSync(Tools)((await askMcp(its.origin, key, 'tools/list')).json).result
    for (const { name, description, inputSchema } of tools) {
      expect(Object.keys(inputSchema.properties).includes('changeId'), name).toBe(name === 'create')
      expect(Object.keys(inputSchema.properties), name).not.toContain('request')
      expect((inputSchema.required ?? []).includes('changeId'), name).toBe(name === 'create')
      expect(description, name).not.toMatch(/changeId|generation/)
    }
    const changeId = agent.changeId(),
      wish = { type: 'folder', title: 'Kept', in: acme.shared, changeId }
    const first = idIn(good(await agent.send('create', wish))),
      again = idIn(good(await agent.send('create', wish)))
    expect(again).toBe(first)
  }, 60_000)
  it('A07 makes another file when an agent gives the ID of an earlier one again', async () => {
    const wish = { type: 'document', in: acme.shared, changeId: 'g1-document' },
      first = idIn(good(await agent.send('create', { ...wish, title: 'Monday' }))),
      other = idIn(good(await agent.send('create', { ...wish, title: 'Tuesday' }))),
      again = idIn(good(await agent.send('create', { ...wish, title: 'Tuesday' })))
    expect(other).not.toBe(first)
    expect(again).toBe(other)
  }, 60_000)
  it('C05 names only what is wrong when an agent sends an empty "seen"', async () => {
    const id = idIn(await makes('Kept')),
      no = await agent.send('edit', { id, baseRevision: 0, seen: [null], edits: cells('A1', 1) })
    expect(no).toMatchObject({ refused: 'invalid' })
    expect(String(no['message'])).toMatch(/seen/)
    expect(String(no['message'])).not.toMatch(/changeId/)
  }, 60_000)
  it('C05 says how to go on when the readings began tasks of their own', async () => {
    const id = idIn(await makes('Side by side')),
      reads = async (seen?: string) =>
        good(await agent.send('fetch', { id, what: 'content', ...(seen === undefined ? {} : { seen: [seen] }) })),
      [one, other] = await Promise.all([reads(), reads()]),
      asks = { id, baseRevision: numberIn(one), edits: cells('A1', 1) },
      no = await agent.send('edit', { ...asks, seen: [idIn(one, 'seen'), idIn(other, 'seen')] })
    expect(String(no['message'])).toMatch(/different tasks.*Read .* again with only the last of them/)
    const read = await reads(idIn(other, 'seen'))
    good(await agent.send('edit', { ...asks, seen: [idIn(read, 'seen')] }))
  }, 60_000)
  it('C05 gives what belongs to another task a word of its own [cap:ACTION-EDIT]', async () => {
    const id = idIn(await makes('Signed in again')),
      theirs = good(await agent.send('fetch', { id, what: 'content' })),
      ours = good(await (await agentOf(acme.boss)).send('fetch', { id, what: 'content' })),
      asks = { id, baseRevision: numberIn(theirs), edits: cells('A1', 1) }
    for (const [request, seen] of [
      [idIn(theirs, 'request'), idIn(ours, 'seen')],
      [idIn(ours, 'request'), idIn(ours, 'seen')],
      [idIn(theirs, 'request'), `${idIn(theirs, 'request')}.99`],
    ])
      expect(await agent.send('edit', { ...asks, request, seen: [seen] })).toMatchObject({ refused: 'other_request' })
  }, 60_000)
})
