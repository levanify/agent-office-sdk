import { isRefusal, type RawEdit } from '@office/core'
import { doc, read, readDocument, writeDocument, type DocReader } from '@office/doc'
import { everyElement, OfficePackage, textOf } from '@office/ooxml'
import { expect, it } from 'vitest'
import { runEdits } from './run-edits.ts'
import { contextFrom, did, openedFrom, settling, type OpenDocument } from './sample-document.ts'
import { documentWith } from './tracked-document.ts'

const edit = 'populate'
const run = (text: string, look = '') =>
  '<w:r>' + (look === '' ? '' : '<w:rPr>' + look + '</w:rPr>') + '<w:t xml:space="preserve">' + text + '</w:t></w:r>'
const paragraph = (...content: readonly string[]) => '<w:p>' + content.join('') + '</w:p>'
const row = (...cells: readonly string[]) =>
  '<w:tr>' + cells.map((cell) => '<w:tc><w:tcPr/>' + paragraph(run(cell)) + '</w:tc>').join('') + '</w:tr>'
const table = (...rows: readonly string[]) =>
  '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>' + rows.join('') + '</w:tbl>'
const letter =
  paragraph(run('Dear {{cli', '<w:b/>'), run('ent}},', '<w:i/>'), run(' {{note?}}')) +
  paragraph(run('Pay {{total:number:#,##0.00}} by {{due:date}} or {{last:date:yyyy-MM-dd}}.')) +
  paragraph(run('{{#visits}}')) +
  paragraph(run('Visit on {{day:date}}')) +
  paragraph(run('Notes: {{remark?}}')) +
  paragraph(run('{{/visits}}')) +
  table(
    row('Item', 'Price'),
    row('{{#items}}{{name}}', '{{price:number}}{{/items}}'),
    row('Total', '{{total:number}}'),
  ) +
  paragraph(run('Regards'))
const values = {
  client: 'Ada {{note?}}',
  note: 'Welcome',
  total: 1234.5,
  due: '2026-12-31',
  last: '2027-01-15',
  visits: [
    { day: '2026-12-01', remark: 'Early' },
    { day: '2026-12-08', remark: null },
  ],
  items: [
    { name: 'Desk', price: 1200 },
    { name: 'Lamp', price: 34.5 },
  ],
}
const sample = (body = letter) => doc.save(readDocument(documentWith(body), 'Invoice').doc)
const populate = (more: Readonly<Record<string, unknown>> = {}) => ({ edit, values, ...more })
const texts = (file: DocReader) => file.paragraphs.map((p) => file.inline(p).text)
const cells = (file: DocReader) =>
  file.blocks
    .filter((b) => b.kind === 'table')
    .flatMap((b) => [...everyElement(b.element)].filter((e) => e.name === 'w:tc').map(textOf))
const lines = (file: DocReader) =>
  file.blocks.flatMap((b) => (b.kind === 'paragraph' ? file.inline(b.element).text : []))
function slots(file: DocReader, role: 'editor' | 'viewer' | 'commenter' = 'editor'): unknown {
  const result = read(file, { role, what: 'object', place: '@slots', after: undefined, limit: 100 })
  return isRefusal(result) ? result.refused : result.objects
}
function refused(file: OpenDocument, edits: readonly RawEdit[]): string | undefined {
  const before = file.save(),
    result = file.request(edits, contextFrom('n'), settling)
  expect(file.save()).toEqual(before)
  return 'refusal' in result ? result.refusal.refused + ' ' + result.refusal.message : undefined
}

it('W01 fills typed slots twice without repeating sections and keeps their look [cap:DO-56] [cap:CMD-DOCUMENT-POPULATE]', () => {
  const result = runEdits(sample(), [populate({ requireAll: true }), populate({ requireAll: true })], contextFrom('f'))
  expect(result).not.toHaveProperty('refused')
  expect(result).toMatchObject({ wrong: undefined })
  if ('refused' in result) throw Error(result.refused)
  const file = readDocument(result.file, 'Again').doc
  expect(lines(file)).toEqual([
    'Dear Ada {{note?}}, Welcome',
    'Pay 1,234.50 by 31 December 2026 or 2027-01-15.',
    'Visit on 1 December 2026',
    'Notes: Early',
    'Visit on 8 December 2026',
    'Notes: ',
    'Regards',
  ])
  expect(cells(file)).toEqual(['Item', 'Price', 'Desk', '1200', 'Lamp', '34.5', 'Total', '1234.5'])
  const bold = file.paragraphs
    .flatMap((p) => [...everyElement(p)])
    .filter((e) => e.name === 'w:r' && [...everyElement(e)].some((x) => x.name === 'w:b'))
  expect(bold.map(textOf)).toEqual(['Dear ', 'Ada {{note?}}'])
})
it('W01 rewrites filled slots and row counts after reopening and leaves other text alone [cap:DO-56] [cap:CMD-DOCUMENT-POPULATE]', () => {
  const first = openedFrom(sample())
  const filled = first.request([populate({ dataRevision: 7 })], contextFrom('a'), settling)
  expect(filled).not.toHaveProperty('refusal')
  const file = openedFrom(doc.save(readDocument(writeDocument(first.reader).bytes, 'Again').doc)),
    context = contextFrom('b')
  did(file, [{ edit: 'setText', at: 'paragraph 7', text: 'Kind regards' }], context)
  const next = { client: 'Ben', visits: [], items: [{ name: 'Chair', price: 1 }] }
  did(file, [{ edit, values: next, dataRevision: 8 }], context)
  expect(lines(file.reader).filter((line) => line !== '')).toEqual([
    'Dear Ben, Welcome',
    'Pay 1,234.50 by 31 December 2026 or 2027-01-15.',
    'Kind regards',
  ])
  expect(cells(file.reader)).toEqual(['Item', 'Price', 'Chair', '1', 'Total', '1234.5'])
  expect(refused(file, [populate({ dataRevision: 7 })])).toMatch(/^changed_since .*8/)
  did(file, [{ edit, values: { visits: values.visits, items: [] }, dataRevision: 8 }], context)
  expect(lines(file.reader).slice(2, 6)).toEqual([
    'Visit on 1 December 2026',
    'Notes: Early',
    'Visit on 8 December 2026',
    'Notes: ',
  ])
  expect(cells(file.reader)).toEqual(['Item', 'Price', 'Total', '1234.5'])
  did(file, [{ edit, values: { items: values.items } }], context)
  expect(cells(file.reader)).toEqual(['Item', 'Price', 'Desk', '1200', 'Lamp', '34.5', 'Total', '1234.5'])
})
it('W01 reports each slot, its state and place to editors only [cap:DO-56] [cap:CMD-DOCUMENT-POPULATE]', () => {
  const file = openedFrom(sample())
  const listed = slots(file.reader)
  expect(listed).toMatchObject([
    { place: 'paragraph 1', kind: 'slot', text: '{{client}}', slot: { name: 'client', type: 'text', state: 'empty' } },
    { place: 'paragraph 1', slot: { name: 'note', optional: true, state: 'empty' } },
    { place: 'paragraph 2', slot: { name: 'total', type: 'number' } },
    { place: 'paragraph 2', slot: { name: 'due', type: 'date' } },
    { place: 'paragraph 2', slot: { name: 'last', type: 'date' } },
    { place: 'paragraph 3', slot: { name: 'visits', type: 'rows', state: 'empty', fields: ['day', 'remark'] } },
    { slot: { name: 'items', type: 'rows', state: 'empty', fields: ['name', 'price'] } },
    { slot: { name: 'total', type: 'number' } },
  ])
  did(file, [{ edit, values: { client: 'Ada', note: null, items: values.items }, dataRevision: 3 }], contextFrom('s'))
  expect(slots(file.reader)).toMatchObject([
    { text: 'Ada', slot: { name: 'client', state: 'filled' } },
    { text: '', slot: { name: 'note', state: 'blank' } },
    { slot: { name: 'total', state: 'empty' } },
    { slot: { name: 'due', state: 'empty' } },
    { slot: { name: 'last', state: 'empty' } },
    { slot: { name: 'visits', state: 'empty' } },
    { slot: { name: 'items', state: 'filled', rows: 2 } },
    { slot: { name: 'total', state: 'empty' } },
  ])
  for (const role of ['viewer', 'commenter'] as const) expect(slots(file.reader, role)).toBe('invalid')
  const clean = OfficePackage.open(writeDocument(file.reader, { copy: 'clean' }).bytes)
  expect(clean.paths.filter((path) => /glossary/i.test(path))).toEqual([])
})
it('W01 names unresolved, mistyped and unknown slots with their places and changes nothing [cap:DO-56] [cap:CMD-DOCUMENT-POPULATE]', () => {
  const file = openedFrom(sample())
  expect(refused(file, [{ edit, values: { client: 'Ada' }, requireAll: true }])).toMatch(
    /^invalid .*total.*paragraph 2.*due.*paragraph 2/,
  )
  const wrong = (input: Readonly<Record<string, unknown>>) => refused(file, [{ edit, values: input }])
  expect(wrong({ total: '12' })).toMatch(/^invalid .*total.*number/)
  expect(wrong({ due: '2026-02-30' })).toMatch(/^invalid .*due.*date/)
  expect(wrong({ client: 4 })).toMatch(/^invalid .*client.*text/)
  expect(wrong({ client: null })).toMatch(/^invalid .*client.*blank/)
  expect(wrong({ cleint: 'Ada' })).toMatch(/^invalid .*cleint/)
  expect(wrong({ items: 'Desk' })).toMatch(/^invalid .*items.*rows/)
  expect(wrong({ client: [] })).toMatch(/^invalid .*client/)
  expect(wrong({ items: [{ name: 'Desk', cost: 4 }] })).toMatch(/^invalid .*cost/)
  expect(refused(file, [{ edit, values: { ...values, items: [{ name: 'Desk' }] }, requireAll: true }])).toMatch(
    /^invalid .*items.*1.*price/,
  )
  const broken = [
    paragraph(run('{{due:date:YY}}')),
    paragraph(run('{{#items}}')) + paragraph(run('{{name}}')),
    paragraph(run('{{/items}}')),
    paragraph(run('{{#a}}')) +
      paragraph(run('{{#b}}')) +
      paragraph(run('x')) +
      paragraph(run('{{/b}}')) +
      paragraph(run('{{/a}}')),
  ]
  for (const text of broken)
    expect(
      refused(openedFrom(sample(paragraph(run('{{client}}')) + text)), [{ edit, values: { client: 'A' } }]),
    ).toMatch(/^invalid .*(due|items|a|b)/)
})
it('W01 A05 fills headers and refuses a prepared population after its paragraph changed [cap:DO-56] [cap:CMD-DOCUMENT-POPULATE]', () => {
  const file = openedFrom(sample())
  did(file, [{ edit: 'setHeaderFooter', kind: 'header', content: [{ paragraph: 'For {{client}}' }] }], contextFrom('h'))
  const other = openedFrom(file.save()),
    prepared = other.request([{ edit, values: { client: 'Ada' } }], contextFrom('p'), settling)
  expect(prepared).not.toHaveProperty('refusal')
  if ('refusal' in prepared) throw Error(prepared.refusal.message)
  const header = other.reader.stories.flatMap((s) => (/header/.test(s.path) ? s.blocks : []))
  expect(header.map((p) => other.reader.inline(p).text)).toEqual(['For Ada'])
  other.takeBack(prepared)
  expect(other.save()).toEqual(file.save())
  did(file, [{ edit: 'setText', at: 'paragraph 7', text: 'Bye' }], contextFrom('q'))
  const beside = openedFrom(file.save())
  expect(beside.accept(prepared.edits, settling)).not.toHaveProperty('refusal')
  expect(texts(beside.reader)).toContain('Bye')
  did(file, [{ edit: 'setText', at: 'paragraph 1', text: 'Hello {{client}}' }], contextFrom('r'))
  expect(file.accept(prepared.edits, settling)).toMatchObject({ refusal: { refused: 'changed_since' } })
})
