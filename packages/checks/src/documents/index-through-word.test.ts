import { doc, readDocument, writeDocument } from '@office/doc'
import { child, childrenOf, everyElement, OfficePackage, textOf } from '@office/ooxml'
import { expect, it } from 'vitest'
import { contextFrom, did, openedFrom, settling } from './sample-document.ts'

const edit = 'setSubjectIndex',
  main = 'word/document.xml'
type Opened = ReturnType<typeof openedFrom>
function marked(levels: readonly (readonly string[])[]) {
  const file = openedFrom(doc.empty('Index')),
    context = contextFrom('s')
  did(
    file,
    [
      {
        edit: 'insertBlocks',
        where: 'end',
        blocks: levels.map((_, n) => ({ paragraph: 'Text ' + (n + 1) })),
      },
    ],
    context,
  )
  const ids = file.reader.blocks.map((block) => block.id)
  const asked = file.request(
    levels.flatMap((level, n) => {
      const at = ids[n]
      return at === undefined ? [] : [{ edit, at, levels: [...level] }]
    }),
    context,
    settling,
  )
  expect(asked).not.toHaveProperty('refusal')
  return { file, context }
}
const saved = ({ reader }: Opened, pages: readonly number[] = []): Uint8Array => {
  const order = reader.blocks.map((block) => block.id)
  return writeDocument(reader, {
    copy: 'full',
    ...(pages.length === 0 ? {} : { pageOf: (id) => pages[order.indexOf(id)]?.toString() }),
  }).bytes
}
function lines(bytes: Uint8Array) {
  const root = OfficePackage.open(bytes).xml(main)
  if (root === undefined) throw Error('Missing Word document')
  return [...everyElement(root)]
    .filter((one) => one.name === 'w:hyperlink')
    .map((link) => {
      const field = child(link, 'w:fldSimple')
      return [
        childrenOf(link, 'w:r').map(textOf).join(''),
        field === undefined ? undefined : textOf(field),
        field?.attributes['w:dirty'],
      ]
    })
}
function asWordSavesIt(bytes: Uint8Array): Uint8Array {
  const pack = OfficePackage.open(bytes),
    written = pack.bytes(main)
  if (written === undefined) throw Error('Missing Word document')
  const text = new TextDecoder()
    .decode(written)
    .replaceAll('</w:sdtPr>', '<w:id w:val="-1986067330"/></w:sdtPr><w:sdtEndPr/>')
    .replaceAll(
      /<w:fldSimple w:instr="([^"]+)"[^>]*>(.*?)<\/w:fldSimple>/g,
      '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve">$1</w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>$2<w:r><w:fldChar w:fldCharType="end"/></w:r>',
    )
    .replaceAll(
      '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></',
      '<w:r><w:fldChar w:fldCharType="end"/></w:r></',
    )
  pack.setBytes(main, new TextEncoder().encode(text))
  return pack.save()
}

it('W06 leaves only the page number to each Word field, so that a refresh in Word keeps commas and ranges [cap:DO-50] [cap:CMD-DOCUMENT-SET-SUBJECT-INDEX]', () => {
  const { file } = marked([['Sales'], ['Sales'], ['Sales'], ['Sales'], ['Sales']])
  expect(lines(saved(file, [1, 1, 2, 3, 7]))).toEqual([
    ['', '1', undefined],
    ['–', '3', undefined],
    [', ', '7', undefined],
  ])
})
it('W06 lists each index page that is not known yet, without asking Word for it too early [cap:DO-50] [cap:CMD-DOCUMENT-SET-SUBJECT-INDEX]', () => {
  const { file } = marked([['Sales'], ['Sales'], ['Costs']])
  expect(lines(saved(file))).toEqual([
    ['', '?', undefined],
    ['', '?', undefined],
    [', ', '?', undefined],
  ])
})
it('W06 W09 refreshes and removes a subject index after Word has saved the document [cap:DO-50] [cap:CMD-DOCUMENT-SET-SUBJECT-INDEX]', () => {
  const { file, context } = marked([['Sales', 'North'], ['Costs'], ['Costs']])
  const back = openedFrom(doc.save(readDocument(asWordSavesIt(saved(file, [1, 1, 2])), 'Index').doc))
  did(back, [{ edit }], context)
  expect(lines(saved(back, [4, 4, 5]))).toEqual([
    ['', '4', undefined],
    ['–', '5', undefined],
    ['', '4', undefined],
  ])
  did(back, [{ edit, remove: true }], context)
  expect(back.reader.blocks).toHaveLength(3)
})
it('W06 W09 still refuses to rebuild an index that holds something of a person [cap:DO-50] [cap:CMD-DOCUMENT-SET-SUBJECT-INDEX]', () => {
  const { file, context } = marked([['Sales'], ['Costs']]),
    word = asWordSavesIt(saved(file, ['1', '2'])),
    pack = OfficePackage.open(word),
    text = new TextDecoder().decode(pack.bytes(main)),
    caption = '<w:r><w:t xml:space="preserve">Costs  </w:t></w:r>'
  expect(text).toContain(caption)
  const refused = [
    caption + '<w:r><w:t>mine</w:t></w:r>',
    caption.replace('<w:r>', '<w:r><w:rPr><w:b/></w:rPr>'),
    caption.replace('Costs', 'Cost'),
    caption + '<w:commentRangeStart w:id="7"/><w:commentRangeEnd w:id="7"/>',
    '<w:ins w:id="8" w:author="Mia" w:date="2026-12-23T00:00:00Z">' + caption + '</w:ins>',
    '<w:bookmarkStart w:id="9" w:name="Mine"/>' + caption + '<w:bookmarkEnd w:id="9"/>',
    caption + '<w:r><w:footnoteReference w:id="2"/></w:r>',
  ].map((changed) => {
    pack.setBytes(main, new TextEncoder().encode(text.replace(caption, changed)))
    const copy = openedFrom(doc.save(readDocument(pack.save(), 'Index').doc)),
      asked = copy.request([{ edit }], context, settling)
    return 'refusal' in asked ? asked.refusal.refused : 'rebuilt'
  })
  expect(refused).toEqual(Array.from({ length: 7 }, () => 'invalid'))
  pack.setBytes(
    main,
    new TextEncoder().encode(
      text.replace(
        caption,
        '<w:proofErr w:type="spellStart"/><w:r w:rsidR="00AA11BB"><w:t>Cos</w:t></w:r><w:r><w:t xml:space="preserve">ts  </w:t></w:r><w:proofErr w:type="spellEnd"/>',
      ),
    ),
  )
  did(openedFrom(doc.save(readDocument(pack.save(), 'Index').doc)), [{ edit }], context)
})
