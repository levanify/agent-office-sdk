import { expect, it } from 'vitest'
import { openFiles } from './changed-in-office.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, idIn, numberIn } from './test-office.ts'

it('W02 keeps a duplicate outline page stable across retries and transports for the same reader [cap:DO-16]', async () => {
  const files = await openFiles()
  try {
    const { boss, origin } = files
    const agent = await agentOf(boss),
      http = overHttp(agent, origin).caller,
      mcp = overMcp(agent, origin)
    const id = idIn(await boss.do('create', { type: 'document', title: 'Repeated headings' }))
    const heading = { paragraph: 'Profit', named: 'Heading 1' }
    const revision = numberIn(await boss.edit(id, [{ edit: 'insertBlocks', where: 'end', blocks: [heading, heading] }]))
    const ask = { id, what: 'outline', limit: 1 }
    const page = await http.do('fetch', ask)
    const next = { ...ask, after: idIn(page, 'next') }
    const second = await mcp.do('fetch', next)
    expect(second['outline']).not.toEqual(page['outline'])
    expect(second).toMatchObject({ revision, outline: [{ depth: 1 }] })
    expect(await http.do('fetch', next)).toMatchObject({ revision, outline: second['outline'] })
    const other = overMcp(await agentOf(boss, true), origin)
    expect(await other.send('fetch', next)).toHaveProperty('refused', 'changed_since')
    expect(await other.do('fetch', ask)).toMatchObject({ revision, outline: page['outline'] })
  } finally {
    await files.close()
  }
}, 120_000)
