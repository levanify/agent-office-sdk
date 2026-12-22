import { isRefusal } from '@office/core'
import { OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { given, openFiles } from './changed-in-office.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, good, idIn, numberIn } from './test-office.ts'

it('W01 L01 adds a reviewed Word sheet range with four live cells and refuses stale, oversized or mixed placements [cap:CMD-DOCUMENT-ADD-TABLE] [cap:DO-42]', async () => {
  const files = await openFiles()
  try {
    const { boss, acme, origin } = files
    const agent = await agentOf(boss),
      http = overHttp(agent, origin).caller,
      mcp = overMcp(agent, origin)
    const artifact = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Model', in: acme.shared }))
    const id = idIn(await boss.do('create', { type: 'document', title: 'Annual traffic', in: acme.shared }))
    const range = 'Sheet1!Z4:AA5'
    const before = numberIn(await http.read(id))
    const edit = async (input: number) =>
      numberIn(
        await boss.edit(artifact, [
          {
            edit: 'setCells',
            at: 'Sheet1!Z4',
            values: [
              ['Input', input],
              ['Double', '=AA4*2'],
            ],
          },
        ]),
      )
    const old = await edit(12),
      sourceRevision = await edit(27)
    const source = { artifact, range, sourceRevision }
    const insert = { edit: 'addTable', where: 'end', source }
    for (const command of [
      { ...insert, source: { artifact, range } },
      { ...insert, source: { ...source, sourceRevision: old } },
      { ...insert, source: { ...source, range: 'Sheet1!A1:BL1' } },
      { ...insert, source: { ...source, range: 'Sheet1!A1:B251' } },
      { ...insert, source: { ...source, range: 'Sheet1!A2:A1' } },
      { ...insert, content: [['Unsafe']] },
      { ...insert, convert: { direction: 'toTable', from: 'paragraph 1', through: 'paragraph 1', delimiter: 'tab' } },
    ]) {
      expect(await mcp.tryEdit(id, [command])).toHaveProperty('refused', 'invalid')
      expect(numberIn(await http.read(id))).toBe(before)
    }
    const written = await http.tryEdit(id, [insert])
    expect(isRefusal(written)).toBe(false)
    const doc = OfficePackage.open(await given(boss, id)).text('word/document.xml') ?? ''
    expect(doc.match(/office:l_/g)).toHaveLength(4)
    expect(doc).toContain('>27<')
    expect(doc).toContain('>54<')
    const cell = await mcp.read(id, { what: 'object', place: 'table 1 B2' })
    expect(cell['objects']).toMatchObject([{ text: '54' }])
    await mcp.do('undo', { of: [idIn(good(written), 'change')] })
    expect(OfficePackage.open(await given(boss, id)).text('word/document.xml')).not.toContain('office:l_')
    expect(numberIn(await http.read(artifact, { place: range }))).toBe(sourceRevision)
  } finally {
    await files.close()
  }
}, 120000)
