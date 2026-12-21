import { actionClient, refuse } from '@office/core'
import { expect, it } from 'vitest'
import { openFiles, sheetWith, cellsIn } from './changed-in-office.ts'
import { agentOf, good, numberIn } from './test-office.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'

it('T13 restores one acknowledged revision after a lost typed reply and a concurrent edit [cap:WORK-K1]', async () => {
  const files = await openFiles()
  try {
    const { boss, acme, mia, origin } = files
    const agent = await agentOf(boss)
    const id = await sheetWith(boss, 'Retry', [[1, 2]], acme.shared)
    const web = overHttp(agent, origin).caller
    const mcp = overMcp(agent, origin)
    let writes = 0
    const sdk = actionClient(async (name, body) => {
      if (name !== 'edit') return agent.send(name, body)
      writes++
      if (writes === 1) {
        good(await web.send(name, body))
        return refuse('unreachable', 'Reply lost')
      }
      return mcp.send(name, body)
    })
    const read = good(await sdk.act('fetch', { id, what: 'content', place: 'Sheet1!A1:B1' }))
    const proposal = {
      id,
      request: read.request,
      seen: [read.seen],
      baseRevision: read.revision,
      changeId: agent.changeId(),
      exactRevision: true,
      edits: [{ edit: 'setCells', at: 'Sheet1!A1', values: [[3]] }],
    }
    const pending = good(sdk.prepare('edit', proposal))
    expect(await pending.send()).toMatchObject({ refused: 'unreachable' })
    expect(writes).toBe(1)
    await mia.edit(id, [{ edit: 'setCells', at: 'Sheet1!B1', values: [[4]] }])
    const recovered = good(await pending.send())
    expect(recovered.status).toBe('done')
    expect(writes).toBe(2)
    const change = recovered.change
    if (change === undefined) throw Error('Missing change')
    expect(numberIn(await boss.read(id))).toBe(read.revision + 2)
    expect(await cellsIn(boss, id, 'Sheet1!A1:B1')).toEqual([[3, 4]])
    for (const who of [agent, web, mcp]) {
      const client = actionClient((name, body) => who.send(name, body))
      expect(await client.act('edit', { ...proposal, changeId: agent.changeId() })).toMatchObject({
        refused: 'changed_since',
      })
      expect(numberIn(await boss.read(id))).toBe(read.revision + 2)
    }
    expect(await sdk.act('undo', { of: [change], changeId: agent.changeId() })).toMatchObject({ status: 'done' })
    expect(await cellsIn(mcp, id, 'Sheet1!A1:B1')).toEqual([[1, 4]])
  } finally {
    await files.close()
  }
}, 120000)
