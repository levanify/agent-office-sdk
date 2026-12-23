import { isRefusal, type RawEdit } from '@office/core'
import { doc, read, readDocument, writeDocument, type DocReader } from '@office/doc'
import { everyElement, OfficePackage, textOf, type Element } from '@office/ooxml'
import { expect, it } from 'vitest'
import { runEdits } from './run-edits.ts'
import { contextFrom, did, openedFrom, sampleDocument, settling, type OpenDocument } from './sample-document.ts'
import { documentWith, trackedDocument } from './tracked-document.ts'

const edit = 'buildingBlock'
const run = (text: string, look = '') =>
  '<w:r>' + (look === '' ? '' : '<w:rPr>' + look + '</w:rPr>') + '<w:t xml:space="preserve">' + text + '</w:t></w:r>'
const paragraph = (content: string) => '<w:p>' + content + '</w:p>'
const sample = (body: string) => doc.save(readDocument(documentWith(body), 'Letters').doc)
const greeting =
  paragraph(
    '<w:bookmarkStart w:id="4" w:name="Client"/>' +
      run('Dear {{cli', '<w:b/>') +
      run('ent}},', '<w:i/>') +
      '<w:bookmarkEnd w:id="4"/>',
  ) +
  paragraph(
    run('We enclose {{count}} files for ') +
      '<w:fldSimple w:instr=" REF Client \\h ">' +
      run('Dear {{client}},') +
      '</w:fldSimple>' +
      '<w:sdt><w:sdtPr><w:id w:val="77"/><w:tag w:val="status"/></w:sdtPr><w:sdtContent>' +
      run(' Open') +
      '</w:sdtContent></w:sdt>',
  ) +
  paragraph(run('Sincerely'))
const save = { edit, library: 'Greeting', blocks: ['paragraph 1', 'paragraph 2'] } as const
const insert = (client: string, count = '2') => ({
  edit,
  library: 'Greeting',
  where: 'end',
  parameters: { client, count },
})
function body(file: DocReader): readonly Element[] {
  const xml = OfficePackage.open(writeDocument(file).bytes).xml('word/document.xml')
  if (xml === undefined) throw Error('Missing Word body')
  return [...everyElement(xml)]
}
const valuesOf = (nodes: readonly Element[], name: string, attribute: string) =>
  nodes.flatMap((e) => (e.name === name ? (e.attributes[attribute] ?? []) : []))
const texts = (file: DocReader) =>
  file.blocks.map((b) => (b.kind === 'paragraph' ? file.inline(b.element).text : b.kind))
function library(file: DocReader, role: 'editor' | 'viewer' | 'commenter' = 'editor'): unknown {
  const result = read(file, { role, what: 'object', place: '@fragments', after: undefined, limit: 100 })
  return isRefusal(result) ? result.refused : result.objects
}
function refused(file: OpenDocument, edits: readonly RawEdit[]): string | undefined {
  const before = file.save(),
    result = file.request(edits, contextFrom('n'), settling)
  expect(file.save()).toEqual(before)
  return 'refusal' in result ? result.refusal.refused + ' ' + result.refusal.message : undefined
}

it('W01 inserts a saved fragment twice with parameters and gives each copy its own bookmarks, references and controls [cap:DO-53] [cap:CMD-DOCUMENT-BUILDING-BLOCK]', () => {
  const start = sample(greeting)
  const result = runEdits(start, [save, insert('Ada'), insert('Ben {{count}}', '')], contextFrom('f'))
  expect(result).not.toHaveProperty('refused')
  expect(result).toMatchObject({ wrong: undefined })
  if ('refused' in result) throw Error(result.refused)
  const file = readDocument(result.file, 'Again').doc
  expect(texts(file)).toEqual([
    'Dear {{client}},',
    'We enclose {{count}} files for Dear {{client}}, Open',
    'Sincerely',
    'Dear Ada,',
    'We enclose 2 files for Dear Ada, Open',
    'Dear Ben {{count}},',
    'We enclose  files for Dear Ben {{count}}, Open',
  ])
  const nodes = body(file),
    names = valuesOf(nodes, 'w:bookmarkStart', 'w:name'),
    codes = valuesOf(nodes, 'w:fldSimple', 'w:instr').map((code) => code.trim().split(/\s+/)[1])
  expect(names).toHaveLength(3)
  expect(new Set(names).size).toBe(3)
  expect(codes).toEqual(names)
  expect(new Set(valuesOf(nodes, 'w:id', 'w:val')).size).toBe(3)
  expect(new Set(valuesOf(nodes, 'w:bookmarkStart', 'w:id')).size).toBe(3)
  const bold = nodes.filter((e) => e.name === 'w:r' && [...everyElement(e)].some((x) => x.name === 'w:b'))
  expect(bold.map((e) => textOf(e))).toEqual(['Dear {{cli', 'Dear Ada', 'Dear Ben {{count}}'])
  const glossary = OfficePackage.open(result.file).relations('word/document.xml')
  expect(glossary.filter((r) => r.type.endsWith('/glossaryDocument'))).toHaveLength(1)
})
it('W01 lists the saved library to editors only and keeps earlier copies when it changes [cap:DO-53] [cap:CMD-DOCUMENT-BUILDING-BLOCK]', () => {
  const file = openedFrom(sample(greeting)),
    context = contextFrom('l')
  const saved = file.request([save], context, settling)
  expect(saved).not.toHaveProperty('refusal')
  expect(library(file.reader)).toMatchObject([
    {
      kind: 'fragment',
      place: '@fragments',
      text: 'Dear {{client}},\nWe enclose {{count}} files for Dear {{client}}, Open',
      fragment: { name: 'Greeting', parameters: ['client', 'count'], blocks: 2 },
    },
  ])
  for (const role of ['viewer', 'commenter'] as const) expect(library(file.reader, role)).toBe('invalid')
  const clean = OfficePackage.open(writeDocument(file.reader, { copy: 'clean' }).bytes)
  expect(clean.paths.filter((path) => /glossary/i.test(path))).toEqual([])
  did(file, [insert('Ada')], context)
  expect(refused(file, [save])).toMatch(/^invalid .*Greeting/)
  did(file, [{ edit, library: 'Greeting', blocks: ['paragraph 3'], replace: true }], context)
  did(file, [{ edit, library: 'Closing', blocks: ['paragraph 3'] }], context)
  expect(library(file.reader)).toMatchObject([
    { fragment: { name: 'Closing' } },
    { text: 'Sincerely', fragment: { name: 'Greeting', parameters: [], blocks: 1 } },
  ])
  const again = readDocument(writeDocument(file.reader).bytes, 'Again').doc
  expect(library(again)).toEqual(library(file.reader))
  did(file, [{ edit, library: 'Greeting', remove: true }], context)
  expect(library(file.reader)).toMatchObject([{ fragment: { name: 'Closing' } }])
  expect(texts(file.reader)[3]).toBe('Dear Ada,')
  expect(refused(file, [{ edit, library: 'Greeting', where: 'end' }])).toMatch(/^invalid /)
})
it('W01 refuses mixed requests, wrong parameters and content that depends on other records without changing the file [cap:DO-53] [cap:CMD-DOCUMENT-BUILDING-BLOCK]', () => {
  const file = openedFrom(sample(greeting))
  const saved = file.request([save], contextFrom('r'), settling)
  expect(saved).not.toHaveProperty('refusal')
  const at = { edit, library: 'Greeting', where: 'end' }
  expect(refused(file, [{ ...at, parameters: { client: 'Ada' } }])).toMatch(/^invalid .*count/)
  expect(refused(file, [{ ...at, parameters: { client: 'Ada', count: '1', extra: 'x' } }])).toMatch(/^invalid .*extra/)
  expect(refused(file, [{ edit, library: 'Greeting' }])).toMatch(/^invalid /)
  expect(refused(file, [{ ...save, where: 'end' }])).toMatch(/^invalid /)
  expect(refused(file, [{ ...at, replace: true }])).toMatch(/^invalid /)
  expect(refused(file, [{ edit, library: 'Missing', remove: true }])).toMatch(/^invalid .*Missing/)
  const memo = openedFrom(sampleDocument()),
    addresses = memo.reader.blocks.map((b) => b.kind + ' ' + b.number)
  const reasons = addresses.flatMap((address) => {
    const result = openedFrom(memo.save()).request(
      [{ edit, library: 'Part', blocks: [address] }],
      contextFrom('m'),
      settling,
    )
    return 'refusal' in result ? [result.refusal.message] : []
  })
  for (const reason of [/footnote/, /linked number/, /table of contents/])
    expect(reasons.some((said) => reason.test(said))).toBe(true)
  const tracked = openedFrom(trackedDocument())
  expect(refused(tracked, [{ edit, library: 'Part', blocks: ['paragraph 1'] }])).toMatch(/^invalid .*tracked change/)
})
it('W02 G01 keeps pictures, links and tables and restarts numbered lists in every copy [cap:DO-53] [cap:CMD-DOCUMENT-BUILDING-BLOCK]', () => {
  const file = openedFrom(doc.save(doc.open(doc.empty('Terms')))),
    context = contextFrom('p'),
    bullet = { numbers: '1.' as const }
  const written = {
    edit: 'insertBlocks',
    where: 'end',
    blocks: [
      { paragraph: 'First', style: { bullet } },
      { paragraph: 'Second', style: { bullet } },
      { picture: { upload: 'u_logo', description: 'Logo' } },
      { paragraph: [{ text: 'Terms', link: 'https://example.com/terms' }] },
      {
        table: {
          content: [
            ['Item', '{{unit}}'],
            ['Fee', '10'],
          ],
          headingRows: 1,
          totalRow: false,
        },
      },
    ],
  }
  did(file, [written], context)
  const blocks = file.reader.blocks.map((b) => b.kind + ' ' + b.number)
  const saved = file.request([{ edit, library: 'Terms 1.0', blocks }], context, settling)
  expect(saved).not.toHaveProperty('refusal')
  const start = file.save()
  const again = (unit: string) => ({ edit, library: 'Terms 1.0', where: 'end', parameters: { unit } })
  const result = runEdits(start, [again('EUR'), again('USD')], contextFrom('q'))
  expect(result).toMatchObject({ wrong: undefined })
  if ('refused' in result) throw Error(result.refused)
  const reopened = readDocument(result.file, 'Again').doc
  const labels = reopened.blocks.flatMap((b) => reopened.label(b.id)?.text ?? [])
  expect(labels).toEqual(['1.', '2.', '1.', '2.', '1.', '2.'])
  const nodes = body(reopened)
  expect(valuesOf(nodes, 'wp:docPr', 'id')).toHaveLength(3)
  expect(new Set(valuesOf(nodes, 'wp:docPr', 'id')).size).toBe(3)
  const pack = OfficePackage.open(result.file),
    known = new Map(pack.relations('word/document.xml').map((r) => [r.id, r.target]))
  for (const [name, attribute] of [
    ['a:blip', 'r:embed'],
    ['w:hyperlink', 'r:id'],
  ] as const) {
    const targets = valuesOf(nodes, name, attribute).map((id) => known.get(id))
    expect(targets).toHaveLength(3)
    expect(new Set(targets).size).toBe(1)
    expect(targets[0]).toBeDefined()
  }
  expect(nodes.filter((e) => e.name === 'w:tc').map((e) => textOf(e))).toEqual(
    ['{{unit}}', 'EUR', 'USD'].flatMap((unit) => ['Item', unit, 'Fee', '10']),
  )
})
it('W01 A05 keeps two names saved at the same time and refuses an insertion after its fragment changed [cap:DO-53] [cap:CMD-DOCUMENT-BUILDING-BLOCK]', () => {
  const start = sample(greeting),
    one = openedFrom(start),
    two = openedFrom(start)
  const first = one.request([save], contextFrom('a'), settling),
    second = two.request([{ edit, library: 'Closing', blocks: ['paragraph 3'] }], contextFrom('b'), settling)
  expect(first).not.toHaveProperty('refusal')
  if ('refusal' in first || 'refusal' in second) throw Error('Expected both saves')
  expect(one.accept(second.edits, settling)).not.toHaveProperty('refusal')
  expect(library(one.reader)).toMatchObject([{ fragment: { name: 'Closing' } }, { fragment: { name: 'Greeting' } }])
  one.takeBack(first)
  expect(library(one.reader)).toMatchObject([{ fragment: { name: 'Closing' } }])
  const closing = { edit, library: 'Closing' },
    copy = openedFrom(one.save()),
    prepared = copy.request([{ ...closing, where: 'end' }], contextFrom('c'), settling)
  if ('refusal' in prepared) throw Error(prepared.refusal.message)
  did(one, [{ ...closing, blocks: ['paragraph 1'], replace: true }], contextFrom('d'))
  const before = one.save()
  expect(one.accept(prepared.edits, settling)).toMatchObject({ refusal: { refused: 'changed_since' } })
  did(one, [{ ...closing, remove: true }], contextFrom('e'))
  expect(one.accept(prepared.edits, settling)).toMatchObject({ refusal: { refused: 'deleted' } })
  expect(one.save()).not.toEqual(before)
})
