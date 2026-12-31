import { Schema } from 'effect'
import { isRefusal, LocalSession, UserText } from '@office/core'
import { child, childrenOf, elementsOf, OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { doc, documents, openSnapshot, read } from '../public.ts'
import { done, host, main } from '../layout/section-widths.cases.ts'

const grid = { edit: 'addTable', headingRows: 0, totalRow: false } as const
const cell = 'table 1 A1',
  table = cell + ' table 1'
function imported() {
  const file = documents.create('Results', host)
  done(
    file.edit([
      { ...grid, where: 'end', content: [['Sales', 'Outside']] },
      { ...grid, where: { after: cell + ' paragraph 1' }, content: [['Sales', 'Costs']] },
    ]),
  )
  return done(documents.importOffice(done(file.exportOffice()).bytes, 'Results.docx', host))
}
function at(file: ReturnType<typeof imported>, place: string) {
  const first = done(file.read({ what: 'object', place })).objects?.[0]
  if (first === undefined) throw Error('Missing ' + place)
  return first
}
it('W03 follows the duplicate inner label through both axis insertions and DOCX reopen [cap:DO-33]', () => {
  const file = imported(),
    before = table + ' A1',
    after = table + ' B2',
    alias = at(file, cell + ' paragraph 2')
  expect(isRefusal(file.read({ what: 'object', place: before }))).toBe(false)
  const target = at(file, before)
  expect(target).toMatchObject({ place: before, text: 'Sales' })
  expect(at(file, before + ' paragraph 1').id).toBe(alias.id)
  const old = read(openSnapshot(done(file.save())), {
    what: 'object',
    place: alias.id,
    role: 'editor',
    after: undefined,
    limit: 1,
    historyDisplay: '2026-12-19',
  })
  expect(done(old).objects?.[0]?.place).toBe(cell + ' paragraph 2')
  done(
    file.edit([
      { edit: 'setText', at: before, text: 'New' },
      { edit: 'insertTableColumns', table, before: 1, count: 1 },
      { edit: 'insertTableRows', table, before: 1, count: 1 },
    ]),
  )
  expect(at(file, after)).toMatchObject({ id: target.id, place: after, text: 'New' })
  expect(openSnapshot(done(file.save())).addressOf(Schema.decodeUnknownSync(UserText)(alias.id))).toBe(
    after + ' paragraph 1',
  )
  done(file.undo())
  expect(at(file, before)).toMatchObject({ id: target.id, text: 'Sales' })
  done(file.redo())
  const copy = done(documents.importOffice(done(file.exportOffice()).bytes, 'Reopened.docx', host))
  expect([cell + ' paragraph 1', 'table 1 B1', after, table + ' C2'].map((p) => at(copy, p).text)).toEqual([
    'Sales',
    'Outside',
    'New',
    'Costs',
  ])
  expect(copy.read({ what: 'object', place: 'table 1 B1 table 1 A1' })).toHaveProperty('refused', 'invalid')
})
it('W03 appends a second table and a grandchild to an imported cell without changing adjacent content [cap:CMD-DOCUMENT-ADD-TABLE] [cap:DO-33]', () => {
  const source = imported(),
    file = new LocalSession(doc, done(source.save()), host),
    second = cell + ' table 2 A1'
  const add = { ...grid, content: [['Sales']], where: { inside: at(source, cell).id } }
  expect(isRefusal(file.applyBatch([add]))).toBe(false)
  const one = done(file.save())
  for (const inside of [table, 'table 1 B2', cell + ' paragraph 1']) {
    expect(file.applyBatch([add, { ...grid, where: { inside } }])).toHaveProperty('refused', 'invalid')
    expect(done(file.save())).toEqual(one)
  }
  done(file.applyBatch([{ ...grid, where: { inside: second }, content: [['Deep']] }]))
  const saved = done(documents.open(done(file.save()), host)),
    bytes = done(saved.exportOffice()).bytes
  const body = child(OfficePackage.open(bytes).xml(main), 'w:body')
  expect(childrenOf(body, 'w:tbl')).toHaveLength(1)
  const outer = child(child(child(body, 'w:tbl'), 'w:tr'), 'w:tc')
  if (outer === undefined) throw Error('Missing host cell')
  expect(
    elementsOf(outer)
      .map((x) => x.name)
      .filter((x) => x !== 'w:tcPr'),
  ).toEqual(['w:p', 'w:tbl', 'w:p', 'w:tbl', 'w:p'])
  const copy = done(documents.importOffice(bytes, 'Nested.docx', host))
  expect(
    [table + ' A1', second + ' paragraph 1', second + ' table 1 A1', 'table 1 B1'].map((p) => at(copy, p).text),
  ).toEqual(['Sales', 'Sales', 'Deep', 'Outside'])
  done(file.undo())
  expect(done(file.save())).toEqual(one)
})
it('W03 bounds table placement through the existing paragraph and block routes [cap:CMD-DOCUMENT-INSERT-BLOCKS] [cap:CMD-DOCUMENT-MOVE-BLOCKS] [cap:DO-33]', () => {
  const file = documents.create('Depth', host)
  const content = [['X']],
    settings = { content, headingRows: 0, totalRow: false }
  done(
    file.edit([
      { ...grid, where: 'end', content },
      { ...grid, where: 'end', content },
    ]),
  )
  for (let i = 1; i < 32; i++) done(file.edit([{ ...grid, where: { after: cell + ' paragraph ' + i }, content }]))
  const where = { after: cell + ' paragraph 32' },
    saved = done(file.save())
  expect(file.edit([{ edit: 'insertBlocks', where, blocks: [{ table: settings }] }])).toHaveProperty(
    'refused',
    'invalid',
  )
  expect(file.edit([{ edit: 'moveBlocks', blocks: ['table 2'], where }])).toHaveProperty('refused', 'invalid')
  expect(file.edit([{ ...grid, where, content }])).toHaveProperty('refused', 'invalid')
  expect(done(file.save())).toEqual(saved)
})
