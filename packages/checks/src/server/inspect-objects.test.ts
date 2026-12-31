import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { openFiles } from './changed-in-office.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, idIn, joins } from './test-office.ts'

const Page = Schema.Struct({
  objects: Schema.Array(
    Schema.Struct({
      place: Schema.String,
      id: Schema.String,
      kind: Schema.String,
      text: Schema.optional(Schema.String),
    }),
  ),
  next: Schema.optional(Schema.String),
})
it('U01 T16 D12 reads stable cell and text IDs, binds object pages to the revision and protects speaker notes', async () => {
  const files = await openFiles(),
    { boss, acme, origin } = files
  try {
    const auth = await agentOf(boss),
      mcp = overMcp(auth, origin),
      http = overHttp(auth, origin).caller
    const viewer = overMcp(await agentOf(await joins(files.office, acme, 'viewer', 'viewer')), origin)
    const create = async (type: string): Promise<string> =>
      idIn(await boss.do('create', { type, title: 'Objects ' + type, in: acme.shared }))
    const id = await create('spreadsheet'),
      what = 'object',
      place = 'Sheet1!A2:B3'
    await boss.edit(id, [
      {
        edit: 'setCells',
        at: 'Sheet1!A2',
        values: [
          [4, '=A2*3'],
          [5, '=A3*3'],
        ],
      },
    ])
    const find = { text: 'A', inside: 'formula' }
    const filtered = Schema.decodeUnknownSync(Page)(await http.do('fetch', { id, what, place, find, limit: 1 }))
    expect(filtered.objects.map((o) => o.place)).toEqual(['Sheet1!B2'])
    expect(filtered.next).toBeTruthy()
    const more = { id, what, place, find, after: filtered.next }
    expect(await mcp.do('fetch', more)).toMatchObject({ objects: [{ place: 'Sheet1!B3', cell: { value: 15 } }] })
    expect(await mcp.send('fetch', { ...more, find: { ...find, text: 'A2' } })).toHaveProperty(
      'refused',
      'changed_since',
    )
    expect(await viewer.do('fetch', { id, what, place, find: { inside: 'value', text: '12' } })).toMatchObject({
      objects: [{ place: 'Sheet1!B2' }],
    })
    const first = await http.do('fetch', { id, what, place, limit: 2 })
    expect(first).toMatchObject({
      objects: [
        { kind: 'cell', place: 'Sheet1!A2', cell: { value: 4 } },
        { kind: 'cell', cell: { value: 12, formula: '=A2*3' } },
      ],
    })
    const page = Schema.decodeUnknownSync(Page)(first),
      address = page.objects[0]?.id
    expect(address).toBeTruthy()
    expect(page.next).toBeTruthy()
    const next = { id, what, place, after: page.next, limit: 2 }
    expect(await mcp.do('fetch', next)).toMatchObject({ objects: [{ place: 'Sheet1!A3' }, { place: 'Sheet1!B3' }] })
    expect(await http.send('fetch', { ...next, place: 'Sheet1!B2' })).toHaveProperty('refused', 'changed_since')
    await boss.edit(id, [{ edit: 'insertRows', before: 'Sheet1!2', count: 1 }])
    expect(await http.send('fetch', more)).toHaveProperty('refused', 'changed_since')
    expect(await mcp.send('fetch', next)).toHaveProperty('refused', 'changed_since')
    expect(await mcp.do('fetch', { id, what, place: address })).toMatchObject({
      objects: [{ id: address, place: 'Sheet1!A3', cell: { value: 4 } }],
    })
    const doc = await create('document'),
      deck = await create('deck')
    await boss.edit(doc, [
      { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Alpha' }, { paragraph: 'Beta' }] },
    ])
    const docPage = await mcp.do('fetch', { id: doc, what })
    const target = Schema.decodeUnknownSync(Page)(docPage).objects.find((entry) => entry.text === 'Alpha')
    expect(target).toBeDefined()
    expect(await http.do('fetch', { id: doc, what, place: target?.id })).toMatchObject({
      objects: [{ text: 'Alpha', id: target?.id }],
    })
    await boss.edit(deck, [
      { edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'Public' },
      { edit: 'setNotes', slide: 'Slide 1', text: 'Private script' },
    ])
    expect(JSON.stringify(await http.do('fetch', { id: deck, what }))).toContain('Private script')
    const publicView = await viewer.do('fetch', { id: deck, what })
    expect(JSON.stringify(publicView)).toContain('Public')
    expect(JSON.stringify(publicView)).not.toContain('Private script')
  } finally {
    await files.close()
  }
}, 120_000)
