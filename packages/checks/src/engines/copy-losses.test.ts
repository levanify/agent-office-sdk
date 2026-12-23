import { isRefusal, type Refusal } from '@office/core'
import { documents } from '@office/doc'
import { shelfContext } from '@office/draw'
import { bytesOfText, everyElement, OfficePackage, readXml, textOfBytes, unpackFiles } from '@office/ooxml'
import { expect, it } from 'vitest'
import { documentWith } from '../documents/tracked-document.ts'
import { dot } from './odt-fixture.ts'
import { hasWord, readRtf, rtfGroups } from './rtf-reader.ts'

const formats = ['odt', 'rtf', 'html'] as const
type Format = (typeof formats)[number]
type Changes = (pack: OfficePackage) => void
type Cutter = NonNullable<ReturnType<typeof shelfContext>['cut']>
const office = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const red = Uint8Array.from(
  atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8DwHwAFBQIAX8jx0gAAAABJRU5ErkJggg=='),
  (letter) => letter.charCodeAt(0),
)
const names = [
  'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"',
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"',
  'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"',
  'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"',
  'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"',
  'xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"',
  'xmlns:v="urn:schemas-microsoft-com:vml"',
  'xmlns:o="urn:schemas-microsoft-com:office:office"',
  'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"',
].join(' ')
const text = (words: string, look = ''): string =>
  `<w:r>${look === '' ? '' : `<w:rPr>${look}</w:rPr>`}<w:t xml:space="preserve">${words}</w:t></w:r>`
const paragraph = (inside: string): string => `<w:p>${inside}</w:p>`
const usual = '<a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm><a:prstGeom prst="rect"/>'
const picture = (relation: string, { crop = '', shape = usual } = {}): string =>
  `<pic:pic><pic:nvPicPr><pic:cNvPr id="3" name="P"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${relation}"/>${crop}<a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr>${shape}</pic:spPr></pic:pic>`
const drawing = (kind: string, inside: string, about = ''): string =>
  `<w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="914400"/><wp:docPr id="2" name="D">${about}</wp:docPr><a:graphic><a:graphicData uri="${kind}">${inside}</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`
const pictures = 'http://schemas.openxmlformats.org/drawingml/2006/picture'
const shapes = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape'
const groups = 'http://schemas.microsoft.com/office/word/2010/wordprocessingGroup'
const box = (inside: string): string =>
  `<w:r><mc:AlternateContent><mc:Choice Requires="wps">${drawing(shapes, `<wps:wsp><wps:spPr/><wps:txbx><w:txbxContent>${inside}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp>`).slice(5, -6)}</mc:Choice></mc:AlternateContent></w:r>`

function value<T>(item: T | Refusal): T {
  if (isRefusal(item)) throw new Error(item.message)
  return item
}
function wordFile(body: string, change: Changes = () => undefined): Uint8Array {
  const pack = OfficePackage.open(documentWith(body)),
    main = 'word/document.xml',
    said = pack.text(main) ?? ''
  pack.setBytes(main, bytesOfText(said.replace('<w:document ', `<w:document ${names} `)))
  pack.setBytes('word/media/dot.png', dot, 'image/png')
  pack.setBytes('word/media/red.png', red, 'image/png')
  const image = (id: string, name: string) => ({
    id,
    type: `${office}/image`,
    target: `word/media/${name}.png`,
    external: false,
  })
  const link = { id: 'rIdLink', type: `${office}/hyperlink`, target: 'https://example.com/plan', external: true }
  pack.setRelations(main, [...pack.relations(main), image('rIdDot', 'dot'), image('rIdRed', 'red'), link])
  change(pack)
  return pack.save()
}
const inXml = (bytes: Uint8Array): string =>
  [...everyElement(readXml(textOfBytes(bytes).replace(/^<!DOCTYPE html>\n/, '')))]
    .map((e) => e.children.filter((c) => typeof c === 'string').join(''))
    .join('|')
function shown(format: Format, bytes: Uint8Array) {
  if (format === 'odt') {
    const files = unpackFiles(bytes),
      content = files.get('content.xml') ?? new Uint8Array()
    return {
      source: textOfBytes(content),
      words: inXml(content),
      pictures: [...files].filter(([path]) => path.startsWith('Pictures/')).map(([, its]) => its),
    }
  }
  if (format === 'rtf') {
    const rtf = readRtf(bytes),
      hex = [...rtfGroups(rtf)]
        .filter((g) => hasWord(g, 'pict'))
        .map((g) => g.items.filter((item) => typeof item === 'string').join(''))
    return {
      source: textOfBytes(bytes),
      words: textOfBytes(bytes),
      pictures: hex.map((said) => Uint8Array.from(said.match(/../g) ?? [], (two) => Number.parseInt(two, 16))),
    }
  }
  const source = textOfBytes(bytes)
  return {
    source,
    words: inXml(bytes),
    pictures: [...source.matchAll(/src="data:image\/png;base64,([^"]+)"/g)].map((m) =>
      Uint8Array.from(atob(m[1] ?? ''), (letter) => letter.charCodeAt(0)),
    ),
  }
}
function copies(file: Uint8Array, cut?: Cutter) {
  const context = () => ({ ...shelfContext(), ...(cut === undefined ? {} : { cut }) }),
    session = value(documents.importOffice(file, 'Launch.docx', { context }))
  try {
    return formats.map((format) => {
      const { bytes, notes } = value(session.exportAs(format))
      return { format, notes, said: notes.join('\n'), ...shown(format, bytes) }
    })
  } finally {
    session.dispose()
  }
}

it('F01 shows the kept part of a cropped picture in ODT, RTF and HTML, and leaves it empty where nothing can cut [cap:DO-70] [cap:DO-71]', () => {
  const crop = '<a:srcRect l="50000"/>',
    file = wordFile(paragraph(text('Before') + drawing(pictures, picture('rIdDot', { crop })))),
    empty = /cropped or unreadable picture could not be shown/i
  for (const { format, pictures: held, said } of copies(file, () => red)) {
    expect([format, held]).toEqual([format, [red]])
    expect([format, said]).not.toEqual([format, expect.stringMatching(/crop/i)])
  }
  for (const { format, pictures: held, said } of copies(file)) {
    expect([format, held.length]).toEqual([format, 1])
    expect([format, held[0]]).not.toEqual([format, dot])
    expect([format, said]).toEqual([format, expect.stringMatching(empty)])
  }
})
it('F01 keeps text boxes, grouped and older pictures, picture links and symbol fonts in every copy [cap:DO-70] [cap:DO-71]', () => {
  const old = `<w:r><w:pict><v:shape style="width:72pt;height:36pt"><v:imagedata r:id="rIdRed"/></v:shape></w:pict></w:r>`,
    link = '<a:hlinkClick r:id="rIdLink"/>'
  const file = wordFile(
    [
      paragraph(text('Anchor') + box(paragraph(text('Boxed words')) + paragraph(text('Second line')))),
      paragraph(text('After the box')),
      paragraph(drawing(groups, `<wpg:wgp><wpg:grpSpPr/>${picture('rIdDot')}${picture('rIdRed')}</wpg:wgp>`)),
      paragraph(old),
      paragraph(drawing(pictures, picture('rIdDot'), link)),
      paragraph('<w:r><w:sym w:font="Wingdings" w:char="F0FC"/></w:r>'),
    ].join(''),
  )
  for (const { format, words, source, pictures: held, said } of copies(file)) {
    expect([format, words.replaceAll('\n', ' ')]).toEqual([
      format,
      expect.stringMatching(/Anchor.*Boxed words.*Second line.*After the box/),
    ])
    expect([format, new Set(held.map((its) => its.length))]).toEqual([format, new Set([dot.length, red.length])])
    expect([format, held.length]).toEqual([format, format === 'odt' ? 2 : 4])
    expect([format, source]).toEqual([format, expect.stringContaining('https://example.com/plan')])
    expect([format, source]).toEqual([format, expect.stringContaining('Wingdings')])
    expect([format, said]).toEqual([format, expect.stringMatching(/text boxes were placed after/i)])
    expect([format, said]).not.toEqual([format, expect.stringMatching(/drawings and embedded objects/)])
  }
})
const cell = (properties: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>${properties}</w:tcPr>${paragraph(text('Cell'))}</w:tc>`
const table = (properties: string, inCell = ''): string =>
  `<w:tbl><w:tblPr>${properties}</w:tblPr><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr>${cell(inCell)}</w:tr></w:tbl>${paragraph('')}`
const field = (code: string, result: string): string =>
  `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>${code}</w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>${text(result)}<w:r><w:fldChar w:fldCharType="end"/></w:r>`
const section = (properties: string): string =>
  `<w:p><w:pPr><w:sectPr>${properties}<w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:pPr></w:p>`
const framed = `${usual}<a:ln w="12700"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln>`
const line = 'w:val="single" w:sz="4" w:space="0" w:color="auto"'
const losses: readonly (readonly [string, RegExp])[] = [
  [paragraph(text('Glow', '<w:shadow/>')), /text effects/i],
  [paragraph(text('Dots', '<w:em w:val="dot"/>')), /text effects/i],
  [
    paragraph(
      '<w:r><w:ruby><w:rubyPr/><w:rt><w:r><w:t>kan</w:t></w:r></w:rt><w:rubyBase><w:r><w:t>Base</w:t></w:r></w:rubyBase></w:ruby></w:r>',
    ),
    /phonetic guides/i,
  ],
  [paragraph(field(' REF Total \\h ', '42')), /other fields/i],
  [
    paragraph(
      `<w:sdt><w:sdtPr><w:id w:val="5"/><w:dropDownList><w:listItem w:value="a"/></w:dropDownList></w:sdtPr><w:sdtContent>${text('Pick')}</w:sdtContent></w:sdt>`,
    ),
    /form fields/i,
  ],
  [paragraph(`<w:pPr><w:framePr w:dropCap="drop" w:lines="2"/></w:pPr>${text('D')}`), /frames and drop capitals/i],
  [
    paragraph(`<w:pPr><w:pBdr><w:between ${line}/></w:pBdr></w:pPr>${text('Lined')}`),
    /lines between and beside paragraphs/i,
  ],
  [section(`<w:pgBorders><w:top ${line}/></w:pgBorders>`), /page borders/i],
  [section('<w:lnNumType w:countBy="1"/>'), /line numbers/i],
  [section('<w:pgNumType w:fmt="lowerRoman" w:start="3"/>'), /page numbers/i],
  [section('<w:footnotePr><w:numFmt w:val="lowerRoman"/></w:footnotePr>'), /notes are numbered/i],
  [table('<w:tblpPr w:horzAnchor="page" w:tblpX="100" w:tblpY="100"/>'), /floating tables/i],
  [table('<w:tblInd w:w="720" w:type="dxa"/>'), /table indents/i],
  [table('<w:bidiVisual/>'), /right to left/i],
  [table('', '<w:textDirection w:val="btLr"/>'), /turned cell text/i],
  [table('', `<w:tcBorders><w:tl2br ${line}/></w:tcBorders>`), /diagonal/i],
  [paragraph(drawing(pictures, picture('rIdDot', { shape: framed }))), /picture frames/i],
]
it('F06 names every loss once in ODT, RTF and HTML copies, and none in a plain document [cap:DO-70] [cap:DO-71]', () => {
  const plain = copies(wordFile(paragraph(text('Plain words')) + table('')))
  for (const { format, notes } of plain) expect([format, notes.length]).toEqual([format, 1])
  for (const [body, note] of losses)
    for (const { format, notes, said } of copies(wordFile(body + paragraph(text('End'))))) {
      expect([format, said]).toEqual([format, expect.stringMatching(note)])
      expect([format, new Set(notes).size]).toEqual([format, notes.length])
    }
})
it('F11 names accepted changes and hidden text in a full copy [cap:DO-70] [cap:DO-71]', () => {
  const by = 'w:id="9" w:author="Ann" w:date="2026-11-03T09:00:00Z"',
    body = paragraph(`${text('Kept')}<w:ins ${by}>${text(' new')}</w:ins>${text(' secret', '<w:vanish/>')}`)
  for (const { format, said, words } of copies(wordFile(body))) {
    expect([format, said]).toEqual([format, expect.stringMatching(/tracked changes were accepted/i)])
    expect([format, said]).toEqual([format, expect.stringMatching(/hidden text was left out/i)])
    expect([format, words]).not.toEqual([format, expect.stringContaining('secret')])
  }
})
