import { expect, it } from 'vitest'
import { openFiles } from './changed-in-office.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, idIn } from './test-office.ts'

it('W01 T16 inspects effective document fonts over HTTP and MCP without changing the revision [cap:DO-01] [cap:ACTION-FETCH]', async () => {
  const files = await openFiles()
  try {
    const { boss, origin } = files, auth = await agentOf(boss)
    const id = idIn(await boss.do('create', { type: 'document', title: 'Font runs' }))
    const saved = await boss.edit(id, [
      { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'A😀' }] },
      { edit: 'setTextStyle', at: 'paragraph 1', part: { find: 'A😀' }, style: { font: 'Arial', size: 11.5, bold: true, colour: '#125678' } },
    ])
    for (const client of [overHttp(auth, origin).caller, overMcp(auth, origin)]) {
      const reply = await client.send('fetch', { id, what: 'object', place: 'paragraph 1' })
      expect(reply).toMatchObject({ revision: saved['revision'], objects: [{ text: 'A😀', runs: [{ from: 0, to: 3, font: 'Arial', size: 11.5, bold: true, colour: '#125678' }] }] })
    }
  } finally { await files.close() }
})
