import { OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { given, openFiles, importCopy, textsOf } from './changed-in-office.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, idIn } from './test-office.ts'

it('W07 A03 originates tracked replacements, additions and deletions and reviews them after DOCX reopen', async () => {
  const files = await openFiles(), { boss, acme, origin } = files
  try {
    const agent = await agentOf(boss), mcp = overMcp(agent, origin), http = overHttp(agent, origin).caller
    const id = idIn(await boss.do('create', { type: 'document', title: 'Review', in: acme.shared }))
    const lines = ['We sold four units.', 'East', 'North West']
    await http.edit(id, [{ edit: 'insertBlocks', where: 'end', blocks: lines.map((paragraph) => ({ paragraph })) }])
    const first = { edit: 'setText', at: 'paragraph 1', tracked: true, part: { find: 'four' }, text: 'five' }
    const change = await mcp.edit(id, [first, { ...first, at: 'paragraph 2', part: { from: 4, to: 4 }, text: ' Asia' }, { ...first, at: 'paragraph 3', part: { find: ' West' }, text: '' }])
    const after = ['We sold five units.', 'East Asia', 'North']
    expect(await textsOf(boss, id)).toEqual(after)
    expect(await http.tryEdit(id, [{ ...first, part: { find: 'five' }, text: 'six' }])).toHaveProperty('refused')
    const bytes = await given(boss, id), xml = OfficePackage.open(bytes).text('word/document.xml') ?? ''
    expect(xml).toContain('<w:delText>four</w:delText>')
    expect(xml).toContain('w:author="')
    expect(xml.match(/<w:ins /g)).toHaveLength(2)
    expect(xml.match(/<w:del /g)).toHaveLength(2)
    const copy = await importCopy(boss, id, 'docx', bytes, acme.shared)
    const reject = await http.edit(copy, [{ edit: 'reviewChanges', changes: 'all', accept: false }])
    expect(await textsOf(boss, copy)).toEqual(lines)
    await mcp.do('undo', { of: [idIn(reject, 'change')] })
    expect(await textsOf(boss, copy)).toEqual(after)
    await mcp.edit(copy, [{ edit: 'reviewChanges', changes: 'all', accept: true }])
    expect(OfficePackage.open(await given(boss, copy)).text('word/document.xml')).not.toMatch(/<w:(ins|del) /)
    expect(await textsOf(boss, copy)).toEqual(after)
    const restored = await http.do('undo', { of: [idIn(change, 'change')] })
    expect(restored).toMatchObject({ status: 'done' })
    expect(await textsOf(boss, id)).toEqual(lines)
  } finally { await files.close() }
}, 120_000)

it('W07 reviews suggestions from two people independently and rejects a font change after importing a separate copy', async () => {
  const files = await openFiles(), { boss, mia, acme, origin } = files
  try {
    const mcp = overMcp(await agentOf(boss), origin)
    const id = idIn(await boss.do('create', { type: 'document', title: 'Two authors', in: acme.shared }))
    const lines = ['Sold 20', 'East sales', 'Outlook']
    await boss.edit(id, [{ edit: 'insertBlocks', where: 'end', blocks: lines.map((paragraph) => ({ paragraph })) }])
    await boss.edit(id, [{ edit: 'setText', tracked: true, at: 'paragraph 1', part: { from: 7, to: 7 }, text: ' units' }])
    await mia.edit(id, [{ edit: 'setText', tracked: true, at: 'paragraph 2', part: { find: 'East ' }, text: '' }])
    await mcp.edit(id, [{ edit: 'setTextStyle', tracked: true, at: 'paragraph 3', part: { find: 'Outlook' }, style: { bold: true } }])
    const bytes = await given(boss, id), xml = OfficePackage.open(bytes).text('word/document.xml') ?? ''
    expect(xml).toContain('w:author="mia"')
    expect(xml).toMatch(/<w:rPrChange [^>]*w:id="[0-9]+"/)
    const copy = await importCopy(boss, id, 'docx', bytes, acme.shared)
    await mcp.edit(copy, [{ edit: 'reviewChanges', changes: 'all', by: 'mia', accept: false }])
    expect(await textsOf(boss, copy)).toEqual(['Sold 20 units', 'East sales', 'Outlook'])
    await boss.edit(copy, [{ edit: 'reviewChanges', changes: ['paragraph 1'], accept: true }])
    const bold = OfficePackage.open(await given(boss, copy)).text('word/document.xml') ?? ''
    expect(bold).toMatch(/<w:b[ />]/)
    expect(bold).toContain('w:rPrChange')
    expect(bold).not.toMatch(/<w:(ins|del) /)
    await mia.edit(copy, [{ edit: 'reviewChanges', changes: 'all', accept: false }])
    const plain = OfficePackage.open(await given(boss, copy)).text('word/document.xml') ?? ''
    expect(plain).not.toMatch(/<w:b[ />]|w:rPrChange/)
    expect(await textsOf(boss, copy)).toEqual(['Sold 20 units', 'East sales', 'Outlook'])
  } finally { await files.close() }
}, 120_000)
