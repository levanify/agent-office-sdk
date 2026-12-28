import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { z } from 'zod'
import { realOffice, type RealOffice } from '../access/office-with-real-files.ts'
import { askMcp, overMcp } from './over-mcp.ts'
import { agentOf, company, good, idIn, listIn, numberIn, saying, type Caller, type Company } from './test-office.ts'

const cells = (at: string, value: unknown) => [{ edit: 'setCells', at: `Sheet1!${at}`, values: [[value]] }],
  Shown = z.object({ cells: z.array(z.array(z.looseObject({ value: z.unknown() }))) }),
  Tools = z.object({
    result: z.object({
      tools: z.array(
        z.object({
          name: z.string(),
          description: z.string(),
          inputSchema: z.object({
            properties: z.record(z.string(), z.unknown()),
            required: z.array(z.string()).optional(),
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
    const its_ = await agentOf(acme.boss)
    key = its_.key
    agent = overMcp(its_, its.origin)
  }, 600_000)
  afterAll(async () => {
    await its.close()
  })
  const makes = async (title: string) =>
      good(await agent.send('create', { type: 'spreadsheet', title, in: acme.shared })),
    valueIn = async (id: string, at: string) =>
      Shown.parse(await agent.send('fetch', { id, what: 'content', place: `Sheet1!${at}` })).cells[0]?.[0]?.value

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
  it('T16 asks a person once, however often the agent asks, and tells the result by the address', async () => {
    const made = await makes('Old plan'),
      wish = { id: idIn(made) },
      first = good(await agent.send('delete', { ...wish, seen: [idIn(made, 'seen')] })),
      again = good(await agent.send('delete', { ...wish, seen: [idIn(first, 'seen')] })),
      third = good(await agent.send('delete', { ...wish, seen: [idIn(first, 'seen')] }))
    expect(first).toMatchObject({ status: 'waiting_for_approval' })
    expect([idIn(again, 'approvalUrl'), idIn(third, 'approvalUrl')]).toEqual(Array(2).fill(idIn(first, 'approvalUrl')))
    good(await acme.boss.approve(first))
    expect(await agent.send('fetch', { id: idIn(first, 'approvalUrl') })).toMatchObject({ state: 'approved' })
    expect(await agent.send('fetch', wish)).toMatchObject({ refused: 'not_found' })
  }, 60_000)
  it('T03 still refuses to write over what somebody else changed since', async () => {
    const id = idIn(await makes('Shared')),
      read = good(await agent.send('fetch', { id, what: 'content', place: 'Sheet1!A1' }))
    await acme.boss.edit(id, cells('A1', 5))
    expect(
      await agent.send('edit', { id, baseRevision: numberIn(read), seen: [idIn(read, 'seen')], edits: cells('A1', 6) }),
    ).toMatchObject({ refused: 'changed_since', message: saying('changed since you read it') })
  }, 60_000)
  it('C05 tells agents of no paperwork, and still takes it from those who send it', async () => {
    const { tools } = Tools.parse((await askMcp(its.origin, key, 'tools/list')).json).result
    for (const { name, description, inputSchema } of tools) {
      expect(Object.keys(inputSchema.properties), name).not.toContain('changeId')
      expect(Object.keys(inputSchema.properties), name).not.toContain('request')
      expect(inputSchema.required ?? [], name).not.toContain('changeId')
      expect(description, name).not.toMatch(/changeId|generation/)
    }
    const changeId = agent.changeId(),
      wish = { type: 'folder', title: 'Kept', in: acme.shared, changeId }
    expect(idIn(good(await agent.send('create', wish)))).toBe(idIn(good(await agent.send('create', wish))))
    expect(
      listIn(good(await agent.send('search', { query: 'Kept' })), 'results', z.object({ id: z.string() })),
    ).toHaveLength(1)
  }, 60_000)
})
