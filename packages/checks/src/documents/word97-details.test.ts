import { Buffer } from 'node:buffer'
import { inflateSync } from 'node:zlib'
import { isRefusal, type Refusal } from '@office/core'
import { documents } from '@office/doc'
import { shelfContext } from '@office/draw'
import { bytesOfText, OfficePackage, textOfBytes } from '@office/ooxml'
import { expect, it } from 'vitest'
import { exchangedDocument } from './exchanged-document.ts'

const side = 16,
  colourAt = (x: number, y: number): number => (x * y + x) % 8,
  weave = Buffer.from(
    [
      '4749463839611000100082000000ff0020df1040bf20609f30807f40a05f50c03f60e01f7021f90401000000002c0000',
      '00001000100040036208214365473107657b71dd5ac421813100dd178e2528929e3a0e46401c4201c0326d1f46410c82',
      '0080e7030a71b3da2d96dcf57ec1e1d30810100cd56b166bc51200df30782c36100400335a9d3e03def0b8fcdddddaeb',
      'e23c79cceebbd973816f09003b',
    ].join(''),
    'hex',
  )
const word = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
  office = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
  types = 'application/vnd.openxmlformats-officedocument.wordprocessingml'
function value<T>(item: T | Refusal): T {
  if (isRefusal(item)) throw new Error(item.message)
  return item
}
const open = (bytes: Uint8Array, name: string) => value(documents.importOffice(bytes, name, { context: shelfContext }))
function copyOf(pack: OfficePackage) {
  const session = open(pack.save(), 'Exchange.docx')
  try {
    return value(session.exportAs('doc'))
  } finally {
    session.dispose()
  }
}
it('F01 F05 keeps the subject, author, keywords and dates of a document in its Word 97 copy [cap:DO-69]', () => {
  const pack = OfficePackage.open(exchangedDocument())
  pack.setBytes(
    'docProps/core.xml',
    bytesOfText(
      '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title>Exchange</dc:title><dc:subject>Résultats 東京</dc:subject><dc:creator>Ana</dc:creator><cp:keywords>books; close</cp:keywords><dc:description>Two lines</dc:description><cp:lastModifiedBy>Ben</cp:lastModifiedBy><dcterms:created xsi:type="dcterms:W3CDTF">2026-11-03T09:00:01Z</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">2026-11-04T10:30:00Z</dcterms:modified></cp:coreProperties>',
    ),
  )
  const back = open(copyOf(pack).bytes, 'Copy.doc')
  try {
    const core = textOfBytes(
      OfficePackage.open(value(back.exportOffice()).bytes).bytes('docProps/core.xml') ?? new Uint8Array(),
    )
    expect([...core.matchAll(/<((?:dc|cp|dcterms):(?!core)\w+)[^>]*>([^<]*)</g)].map((m) => [m[1], m[2]])).toEqual([
      ['dc:title', 'Exchange'],
      ['dc:subject', 'Résultats 東京'],
      ['dc:creator', 'Ana'],
      ['cp:keywords', 'books; close'],
      ['dc:description', 'Two lines'],
      ['cp:lastModifiedBy', 'Ben'],
      ['dcterms:created', '2026-11-03T09:00:01Z'],
      ['dcterms:modified', '2026-11-04T10:30:00Z'],
    ])
  } finally {
    back.dispose()
  }
})
it('F01 F05 keeps a GIF picture in a Word 97 copy as a PNG picture with the same dots [cap:DO-69]', () => {
  const pack = OfficePackage.open(exchangedDocument()),
    main = 'word/document.xml',
    drawing =
      '<w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="190500" cy="190500"/><wp:docPr id="9" name="Mark" descr="A weave"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="9" name="mark.gif"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdMark"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="190500" cy="190500"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>'
  pack.setBytes(
    main,
    bytesOfText(
      textOfBytes(pack.bytes(main) ?? new Uint8Array()).replace('<w:r><w:t>Closing words</w:t></w:r>', `$&${drawing}`),
    ),
  )
  pack.setBytes('word/media/mark.gif', weave, 'image/gif')
  pack.setRelations(main, [
    ...pack.relations(main),
    { id: 'rIdMark', type: `${office}/image`, target: 'word/media/mark.gif', external: false },
  ])
  const copy = copyOf(pack),
    back = open(copy.bytes, 'Copy.doc')
  expect(copy.notes.join()).not.toContain('picture that the DOC format cannot hold')
  try {
    const parts = OfficePackage.open(value(back.exportOffice()).bytes),
      [path = ''] = parts.paths.filter((one) => one.startsWith('word/media/')),
      png = Buffer.from(parts.bytes(path) ?? []),
      size = png.readUInt32BE(33)
    expect(path).toMatch(/\.png$/)
    expect([png.readUInt32BE(16), png.readUInt32BE(20)]).toEqual([side, side])
    const dots = inflateSync(png.subarray(41, 41 + size))
    expect(
      Array.from({ length: side }, (_, y) =>
        Array.from({ length: side }, (_x, x) => dots.subarray(y * (4 * side + 1) + 1 + 4 * x).readUInt32BE(0)),
      ),
    ).toEqual(
      Array.from({ length: side }, (_, y) =>
        Array.from({ length: side }, (_x, x) => {
          const colour = colourAt(x, y)
          return colour === 0 ? 0 : Buffer.from([32 * colour, 255 - 32 * colour, 16 * colour, 255]).readUInt32BE(0)
        }),
      ),
    )
    expect(textOfBytes(parts.bytes(main) ?? new Uint8Array())).toContain('descr="A weave"')
  } finally {
    back.dispose()
  }
})
it('F01 P05 says that a Word 97 copy loses which comment answers another and which is resolved [cap:DO-69]', () => {
  const pack = OfficePackage.open(exchangedDocument()),
    main = 'word/document.xml',
    names = `xmlns:w="${word}" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="w14 w15"`,
    comment = (id: number, by: string, text: string): string =>
      `<w:comment w:id="${id}" w:author="${by}" w:date="2026-11-03T09:00:00Z" w:initials="${by[0]}"><w:p w14:paraId="0000000${id}"><w:r><w:t>${text}</w:t></w:r></w:p></w:comment>`
  pack.setBytes(
    main,
    bytesOfText(
      textOfBytes(pack.bytes(main) ?? new Uint8Array()).replace(
        '<w:r><w:t>Closing words</w:t></w:r>',
        '<w:commentRangeStart w:id="1"/><w:commentRangeStart w:id="2"/>$&<w:commentRangeEnd w:id="1"/><w:commentRangeEnd w:id="2"/><w:r><w:commentReference w:id="1"/></w:r><w:r><w:commentReference w:id="2"/></w:r>',
      ),
    ),
  )
  pack.setBytes(
    'word/comments.xml',
    bytesOfText(`<w:comments ${names}>${comment(1, 'Ana', 'Is this right?')}${comment(2, 'Ben', 'Yes')}</w:comments>`),
    `${types}.comments+xml`,
  )
  pack.setBytes(
    'word/commentsExtended.xml',
    bytesOfText(
      `<w15:commentsEx ${names}><w15:commentEx w15:paraId="00000001" w15:done="1"/><w15:commentEx w15:paraId="00000002" w15:paraIdParent="00000001" w15:done="1"/></w15:commentsEx>`,
    ),
    `${types}.commentsExtended+xml`,
  )
  pack.setRelations(main, [
    ...pack.relations(main),
    { id: 'rIdSaid', type: `${office}/comments`, target: 'word/comments.xml', external: false },
    {
      id: 'rIdSaidMore',
      type: 'http://schemas.microsoft.com/office/2011/relationships/commentsExtended',
      target: 'word/commentsExtended.xml',
      external: false,
    },
  ])
  const { notes } = copyOf(pack)
  expect(notes).toContain('Left out of the conversion: which comment a comment answers')
  expect(notes).toContain('Left out of the conversion: that a comment is resolved (2)')
})
