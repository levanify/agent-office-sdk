import { expect, it } from 'vitest'
import { given, openFiles, importCopy, textsOf } from './changed-in-office.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, idIn } from './test-office.ts'

it('W01 L05 cites one source twice, changes the author and title once, reopens DOCX and undoes the change across transports', async () => {
  const files = await openFiles(), { boss, acme, origin } = files
  try {
    const agent = await agentOf(boss), mcp = overMcp(agent, origin), http = overHttp(agent, origin).caller
    const id = idIn(await boss.do('create', { type: 'document', title: 'Brief', in: acme.shared }))
    await http.edit(id, [{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Sales rose.' }, { paragraph: 'Costs fell.' }] }])
    const source = { edit: 'setBibliographySource', key: 'report', author: 'K. Lee', year: 2026, title: 'Q3 results', url: 'https://example.com/report' }
    await mcp.edit(id, [{ ...source, citeAt: ['paragraph 1', 'paragraph 2'] }])
    const before = await textsOf(boss, id)
    expect(before).toContain('Sales rose. (K. Lee, 2026)')
    expect(before).toContain('Costs fell. (K. Lee, 2026)')
    expect(before.filter((line) => line.includes('Q3 results'))).toHaveLength(1)
    const changed = { ...source, author: 'A. Ng', title: 'Final results' }
    const revision = await http.edit(id, [changed])
    const after = await textsOf(boss, id)
    expect(after).toContain('Sales rose. (A. Ng, 2026)')
    expect(after).toContain('Costs fell. (A. Ng, 2026)')
    expect(after.filter((line) => line.includes('Final results'))).toHaveLength(1)
    expect(after.join(' ')).not.toContain('Q3 results')
    const copy = await importCopy(boss, id, 'docx', await given(boss, id), acme.shared)
    expect(await textsOf(boss, copy)).toEqual(after)
    await mcp.edit(copy, [{ ...source, citeAt: ['paragraph 2'] }])
    expect(await textsOf(boss, copy)).toEqual(before)
    await mcp.do('undo', { of: [idIn(revision, 'change')] })
    expect(await textsOf(boss, id)).toEqual(before)
  } finally { await files.close() }
}, 120_000)
