import { expect, it } from 'vitest'
import { cellsIn, openFiles, sheetWith } from './changed-in-office.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf } from './test-office.ts'

it('T16 refuses oversized batches on both transports without writing the valid prefix [cap:SDK-LOCAL-BATCH]', async () => {
  const { close, boss, acme, origin } = await openFiles()
  try {
    const agent = await agentOf(boss), http = overHttp(agent, origin).caller, mcp = overMcp(agent, origin)
    const id = await sheetWith(boss, 'Boundary', [[3]], acme.shared)
    const batch = Array.from({ length: 1_001 }, (_, i) => ({ edit: 'setCells', at: 'Sheet1!A1', values: [[i]] }))
    for (const client of [http, mcp]) {
      expect(await client.tryEdit(id, batch)).toHaveProperty('refused', 'invalid')
      expect(await cellsIn(boss, id, 'Sheet1!A1')).toEqual([[3]])
    }
  } finally { await close() }
}, 120_000)
