import { Buffer } from 'node:buffer'
import { isRefusal, type Refusal } from '@office/core'
import { documents } from '@office/doc'
import { shelfContext } from '@office/draw'
import { bytesOfText, OfficePackage, textOfBytes } from '@office/ooxml'
import { expect, it } from 'vitest'
import { exchangedDocument } from './exchanged-document.ts'
import { dot, oldReport } from './old-report.ts'

type Session = ReturnType<typeof documents.create>
interface Copy {
  readonly bytes: Uint8Array
  readonly type: string
  readonly ending: string
  readonly notes: readonly string[]
}
interface Converts {
  readonly exportAs: (format: 'doc') => Copy | Refusal
}
interface Written {
  readonly copy: Copy | Refusal
  readonly parts: OfficePackage | undefined
}
function value<T>(item: T | Refusal): T {
  if (isRefusal(item)) throw new Error(item.message)
  return item
}
const open = (bytes: Uint8Array, name: string): Omit<Session, 'exportAs'> & Converts =>
  value(documents.importOffice(bytes, name, { context: shelfContext }))
function through(bytes: Uint8Array, name: string): Written {
  const from = open(bytes, name)
  expect(() => from.exportAs('doc')).not.toThrow()
  const copy = from.exportAs('doc')
  from.dispose()
  if (isRefusal(copy)) return { copy, parts: undefined }
  const back = open(copy.bytes, 'Copy.doc')
  try {
    return { copy, parts: OfficePackage.open(value(back.exportOffice()).bytes) }
  } finally {
    back.dispose()
  }
}
const words = (pack: OfficePackage | undefined, path: string): string =>
  textOfBytes(pack?.bytes(path) ?? new Uint8Array())
const plain = (xml: string): string =>
  xml
    .replace(/^<\?xml[^>]*>\s*/, '')
    .replaceAll(/<w:p[ >/]/g, '|$&')
    .replaceAll(/<[^>]+>/g, '')
const notesOf = ({ copy }: Written): readonly string[] => (isRefusal(copy) ? [copy.message] : copy.notes)
const changed = (path: string, change: (xml: string) => string): Uint8Array => {
  const pack = OfficePackage.open(exchangedDocument())
  pack.setBytes(path, bytesOfText(change(words(pack, path))))
  return pack.save()
}

it('F01 F05 writes lists, merged cells, tracked words, fields, links and sections into a Word 97 copy [cap:DO-69]', () => {
  const written = through(exchangedDocument(), 'Exchange.docx'),
    main = words(written.parts, 'word/document.xml')
  expect(plain(main)).toBe(
    '|Results|See  HYPERLINK "https://example.com/filing" the filing and  REF Results \\h Results|Open the books|Close the books|Region|Revenue||2025|2026|North|48|57|Growth was 10%12%||Closing words',
  )
  expect(main.match(/<w:pStyle w:val="[^"]+"\/>/g)).toEqual(['<w:pStyle w:val="heading1"/>'])
  expect(main.match(/<w:numPr>/g)).toHaveLength(2)
  expect(words(written.parts, 'word/numbering.xml')).toMatch(
    /<w:start w:val="4"\/><w:numFmt w:val="upperRoman"\/>.*<w:lvlText w:val="Step %1:"\/>/s,
  )
  expect(main.match(/<w:tblHeader\/>/g)).toHaveLength(1)
  expect(main.match(/<w:gridSpan w:val="2"\/>/g)).toHaveLength(1)
  expect(main.match(/<w:vMerge[^>]*>/g)).toEqual(['<w:vMerge w:val="restart"/>', '<w:vMerge/>'])
  expect(main).toMatch(
    /<w:del [^>]*w:author="Reviewer One" w:date="2026-11-03T09:00:00Z"[^>]*>.*<w:delText>10%<\/w:delText>.*<w:ins [^>]*w:author="Reviewer One" w:date="2026-11-03T09:00:00Z"[^>]*>.*<w:t>12%<\/w:t>/s,
  )
  expect(main).toMatch(/<w:bookmarkStart [^>]*w:name="Results"[^>]*\/>.*Results.*<w:bookmarkEnd /s)
  expect(main).toMatch(/<w:pgSz w:w="11906" w:h="16838"\/>.*<w:pgSz w:w="16838" w:h="11906" w:orient="landscape"\/>/s)
  expect(main).toMatch(/<w:cols w:num="2" w:space="720"\/>/)
  expect(plain(words(written.parts, 'word/header1.xml'))).toBe('|Group report')
  expect(isRefusal(written.copy) ? '' : [written.copy.type, written.copy.ending]).toEqual(['application/msword', 'doc'])
})
it('F01 F05 writes styles, looks, a note, a comment, a header and a picture into a Word 97 copy [cap:DO-69]', () => {
  const written = through(oldReport(), 'Report.doc'),
    main = words(written.parts, 'word/document.xml')
  expect(plain(main)).toBe(
    '|Results|Revenue grew 12% in 東京|Open the books|Close the books|Region|Revenue||2025|2026|See  REF Results \\h Results|Growth was 10%12%||Words in a box|Last of the first section|Closing words',
  )
  expect(main).toMatch(/<w:rPr><w:b\/><w:color w:val="C01020"\/><w:sz w:val="28"\/><\/w:rPr><w:t>12%<\/w:t>/)
  expect(main).toMatch(/<w:spacing w:after="240"\/><w:jc w:val="center"\/>/)
  expect(main).toMatch(/<w:rStyle w:val="Quiet"\/><w:i w:val="0"\/><\/w:rPr><w:t>Closing words/)
  expect(words(written.parts, 'word/styles.xml')).toMatch(
    /<w:name w:val="heading 1"\/>.*<w:keepNext\/>.*<w:sz w:val="32"\/>/s,
  )
  expect(plain(words(written.parts, 'word/header1.xml'))).toBe('|Group report|Words above the page')
  expect(plain(words(written.parts, 'word/footnotes.xml'))).toContain('| Before tax')
  expect(main).toMatch(/<w:footnoteReference w:id="2"\/>/)
  expect(words(written.parts, 'word/comments.xml')).toMatch(/w:author="Ana"[^>]*w:initials="AB".*Check this number/s)
  expect(main).toMatch(/<w:commentRangeStart w:id="0"\/>.*12%.*<w:commentRangeEnd w:id="0"\/>/s)
  expect(main).toMatch(/<wp:extent cx="914400" cy="228600"\/>.*descr="A red dot"/s)
  const pictures = written.parts?.paths.filter((path) => path.startsWith('word/media/')) ?? []
  expect(pictures.map((path) => Buffer.from(written.parts?.bytes(path) ?? []).equals(dot))).toEqual([true])
  expect(words(written.parts, 'word/settings.xml')).toContain('<w:trackRevisions/>')
  expect(notesOf(written)).toContain(
    'Left out of the conversion: the place of a text box, whose words now stand beside its paragraph (2)',
  )
})
it('F01 P05 says what a Word 97 copy cannot hold and keeps the words around it [cap:DO-69]', () => {
  const row = `<w:tr>${Array.from({ length: 64 }, (_, i) => `<w:tc><w:tcPr><w:tcW w:w="140" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>c${i + 1}</w:t></w:r></w:p></w:tc>`).join('')}</w:tr>`,
    wide = `<w:tbl><w:tblPr/><w:tblGrid>${'<w:gridCol w:w="140"/>'.repeat(64)}</w:tblGrid>${row}</w:tbl>`,
    choice = '<w:sdt><w:sdtPr/><w:sdtContent><w:p><w:r><w:t>Chosen words</w:t></w:r></w:p></w:sdtContent></w:sdt>',
    from = changed('word/document.xml', (xml) => xml.replace(/<w:p><w:r><w:t>Closing/, `${choice}${wide}$&`)),
    written = through(from, 'Wide.docx'),
    main = plain(words(written.parts, 'word/document.xml'))
  expect(main).toContain('|Chosen words|c1|c2')
  expect(main).toContain('|c63|Closing words')
  expect(notesOf(written)).toContain('Left out of the conversion: table cells after number 63')
})
it('F01 P05 gives the same Word 97 bytes twice and refuses a document that restricts editing [cap:DO-69]', () => {
  const session = open(exchangedDocument(), 'Exchange.docx')
  try {
    const [once, again] = [value(session.exportAs('doc')).bytes, value(session.exportAs('doc')).bytes]
    expect(Buffer.compare(once, again)).toBe(0)
  } finally {
    session.dispose()
  }
  const locked = changed('word/settings.xml', (xml) =>
    xml.replace(/(<w:settings[^>]*>)/, '$1<w:documentProtection w:edit="readOnly" w:enforcement="1"/>'),
  )
  expect(through(locked, 'Locked.docx').copy).toHaveProperty('refused', 'unsupported')
})
