import { expect, it } from 'vitest'
import { readDeck, shapesOn, valueAt } from '@office/deck'
import { given, openFiles, sheetWith } from './changed-in-office.ts'
import { agentOf, holding, idIn, numberIn } from './test-office.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'

const frame = { edit: 'addTable', slide: 'Slide 1', name: 'Model', position: { x: 20, y: 40, width: 320, height: 120 } }
const place = 'Slide 1/Model'
it('L01 L05 creates a calculated slide table with one inspected command, retries once and undoes it independently [cap:SL-34] [cap:CMD-DECK-ADD-TABLE]', async () => {
  const files = await openFiles()
  try {
    const { boss, origin, acme } = files,
      auth = await agentOf(boss),
      http = overHttp(auth, origin).caller,
      mcp = overMcp(auth, origin)
    const id = idIn(await boss.do('create', { type: 'deck', title: 'Report', in: acme.shared }))
    await boss.edit(id, [{ edit: 'addSlide', where: 'end', layout: 'Blank' }])
    const model = await sheetWith(
      boss,
      'Plan',
      [
        ['Input', 16],
        ['Treble', '=B1*3'],
      ],
      acme.shared,
    )
    const range = 'Sheet1!A1:B2',
      revision = numberIn(await mcp.read(model, { place: range }))
    const detail = await http.do('fetch', { id, what: 'capabilities', place: frame.edit })
    expect(detail).toHaveProperty('operations.0.schema.properties.source.properties.range.type', 'string')
    const preview = await http.do('fetch', { id, what: 'outline' })
    const request = {
      id,
      changeId: http.changeId(),
      baseRevision: numberIn(preview),
      seen: [idIn(preview, 'seen')],
      request: idIn(preview, 'request'),
      edits: [{ ...frame, source: { artifact: model, range, sourceRevision: revision } }],
    }
    const created = await mcp.do('edit', request)
    expect(idIn(await http.do('edit', request), 'change')).toBe(idIn(created, 'change'))
    const saved = async () => readDeck(await given(boss, id)).deck
    const deck = await saved()
    expect(shapesOn(deck.tree(deck.slides[0]?.path ?? '')).map((s) => s.name)).toEqual(['Model'])
    expect(valueAt(deck, place)?.shown).toEqual([
      ['Input', '16'],
      ['Treble', '48'],
    ])
    expect(deck.margin.links.map((l) => [l.artifact, l.revision])).toEqual(
      Array.from({ length: 4 }, () => [model, revision]),
    )
    expect((await mcp.do('fetch', { id, what: 'trace', place }))['sources']).toEqual(
      holding({ id: model, state: 'current', value: '48' }),
    )
    await http.do('undo', { of: [idIn(created, 'change')] })
    const undone = await saved()
    expect(shapesOn(undone.tree(undone.slides[0]?.path ?? ''))).toHaveLength(0)
    expect(undone.margin.links).toHaveLength(0)
    expect(await mcp.read(model, { place: 'Sheet1!B2' })).toMatchObject({ revision, cells: [[{ value: 48 }]] })
  } finally {
    await files.close()
  }
}, 120000)
it('L01 refuses to place private spreadsheet results in a shared slide without source access [cap:SL-34]', async () => {
  const files = await openFiles()
  try {
    const { boss, origin, acme, mia } = files
    const id = idIn(await boss.do('create', { type: 'deck', title: 'Public report', in: acme.shared }))
    const earlier = await boss.edit(id, [{ edit: 'addSlide', where: 'end', layout: 'Blank' }])
    const model = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Private plan' }))
    await boss.edit(model, [{ edit: 'setCells', at: 'Sheet1!A1', values: [['Restricted', 3709]] }])
    const editor = overMcp(await agentOf(mia), origin)
    const answer = await editor.tryEdit(id, [{ ...frame, source: { artifact: model, range: 'Sheet1!A1:B1' } }])
    expect(answer).toHaveProperty('refused', 'invalid')
    expect(JSON.stringify(answer)).not.toMatch(/Restricted|3709|Private plan|is not known/)
    expect(numberIn(await boss.read(id))).toBe(numberIn(earlier))
    const { deck } = readDeck(await given(boss, id))
    expect(shapesOn(deck.tree(deck.slides[0]?.path ?? ''))).toHaveLength(0)
    expect(deck.margin.links).toHaveLength(0)
  } finally {
    await files.close()
  }
}, 120000)
