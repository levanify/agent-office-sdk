import { describe, expect, it } from 'vitest'
import { bytesOfText } from '../xml/encoding.ts'
import { OfficePackage } from '../package/office-package.ts'
import { readXml } from '../xml/read.ts'
import { checkPackage } from './check-package.ts'
import { checkShapeIds } from './drawing-rules.ts'

const office = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
  kinds = 'application/vnd.openxmlformats-officedocument.'
const rel = (id: string, kind: string, target: string): string =>
    `<Relationship Id="${id}" Type="${office}/${kind}" Target="${target}"/>`,
  rels = (items: string): string =>
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${items}</Relationships>`
const types = (...list: readonly (readonly [string, string])[]): string =>
  `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>${list.map(([path, kind]) => `<Override PartName="/${path}" ContentType="${kinds}${kind}+xml"/>`).join('')}</Types>`
const main = `xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${office}"`
const shape = (id: number): string =>
    `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="S"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/></p:sp>`,
  tree = (shapes: string): string =>
    `<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${shapes}</p:spTree></p:cSld>`
const map =
  '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>'
const deck: Readonly<Record<string, string>> = {
  '[Content_Types].xml': types(
    ['ppt/presentation.xml', 'presentationml.presentation.main'],
    ['ppt/slides/slide1.xml', 'presentationml.slide'],
    ['ppt/slideLayouts/slideLayout1.xml', 'presentationml.slideLayout'],
    ['ppt/slideMasters/slideMaster1.xml', 'presentationml.slideMaster'],
  ),
  '_rels/.rels': rels(rel('rId1', 'officeDocument', 'ppt/presentation.xml')),
  'ppt/presentation.xml': `<p:presentation ${main}><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst><p:sldIdLst><p:sldId id="256" r:id="rId2"/></p:sldIdLst><p:sldSz cx="9144000" cy="6858000"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>`,
  'ppt/_rels/presentation.xml.rels': rels(
    rel('rId1', 'slideMaster', 'slideMasters/slideMaster1.xml') + rel('rId2', 'slide', 'slides/slide1.xml'),
  ),
  'ppt/slides/slide1.xml': `<p:sld ${main}>${tree(shape(2) + shape(3))}</p:sld>`,
  'ppt/slides/_rels/slide1.xml.rels': rels(rel('rId1', 'slideLayout', '../slideLayouts/slideLayout1.xml')),
  'ppt/slideLayouts/slideLayout1.xml': `<p:sldLayout ${main}>${tree('')}</p:sldLayout>`,
  'ppt/slideLayouts/_rels/slideLayout1.xml.rels': rels(rel('rId1', 'slideMaster', '../slideMasters/slideMaster1.xml')),
  'ppt/slideMasters/slideMaster1.xml': `<p:sldMaster ${main}>${tree('')}${map}<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst></p:sldMaster>`,
  'ppt/slideMasters/_rels/slideMaster1.xml.rels': rels(rel('rId1', 'slideLayout', '../slideLayouts/slideLayout1.xml')),
}
const word = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
const document: Readonly<Record<string, string>> = {
  '[Content_Types].xml': types(
    ['word/document.xml', 'wordprocessingml.document.main'],
    ['word/styles.xml', 'wordprocessingml.styles'],
    ['word/comments.xml', 'wordprocessingml.comments'],
  ),
  '_rels/.rels': rels(rel('rId1', 'officeDocument', 'word/document.xml')),
  'word/_rels/document.xml.rels': rels(rel('rId1', 'styles', 'styles.xml') + rel('rId2', 'comments', 'comments.xml')),
  'word/styles.xml': `<w:styles ${word}><w:style w:type="paragraph" w:styleId="Body"><w:name w:val="Body"/></w:style></w:styles>`,
  'word/comments.xml': `<w:comments ${word}><w:comment w:id="0" w:author="A"><w:p/></w:comment></w:comments>`,
  'word/document.xml': `<w:document ${word}><w:body><w:p><w:pPr><w:pStyle w:val="Body"/></w:pPr><w:bookmarkStart w:id="1" w:name="a"/><w:r><w:t>x</w:t></w:r><w:bookmarkEnd w:id="1"/><w:r><w:commentReference w:id="0"/></w:r><w:ins w:id="5" w:author="A"/></w:p><w:tbl><w:tblPr/><w:tblGrid/><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl><w:sectPr/></w:body></w:document>`,
}
const packed = (parts: Readonly<Record<string, string>>): OfficePackage =>
  new OfficePackage(
    new Map(Object.entries(parts).map(([path, text]): readonly [string, Uint8Array] => [path, bytesOfText(text)])),
  )
function broken(whole: Readonly<Record<string, string>>, path: string, from: string, to: string): readonly string[] {
  const text = whole[path] ?? ''
  expect(text).toContain(from)
  return checkPackage(packed({ ...whole, [path]: text.replace(from, to) })).map((f) => f.kind)
}
describe('our check of decks and documents', () => {
  it('F09 finds nothing in good ones', () => {
    expect([...checkPackage(packed(deck)), ...checkPackage(packed(document))]).toEqual([])
  })
  it.each<readonly [string, string, string, string]>([
    ['ppt/slides/slide1.xml', 'id="3"', 'id="2"', 'same id'],
    ['ppt/presentation.xml', 'id="256"', 'id="7"', 'number out of range'],
    [
      'ppt/presentation.xml',
      '<p:sldId id="256" r:id="rId2"/>',
      '<p:sldId id="256" r:id="rId2"/><p:sldId id="257" r:id="rId2"/>',
      'same id',
    ],
    ['ppt/slideMasters/slideMaster1.xml', 'id="2147483649"', 'id="2147483648"', 'same id'],
    ['ppt/slides/_rels/slide1.xml.rels', 'slideLayout1.xml', 'slideLayout2.xml', 'relation without target'],
    [
      'ppt/presentation.xml',
      '<p:sldSz cx="9144000" cy="6858000"/><p:notesSz cx="6858000" cy="9144000"/>',
      '<p:notesSz cx="6858000" cy="9144000"/><p:sldSz cx="9144000" cy="6858000"/>',
      'wrong order',
    ],
  ])('F09 finds what is wrong in %s: %s', (path, from, to, kind) => {
    expect(broken(deck, path, from, to)).toContain(kind)
  })
  it.each<readonly [string, string, string]>([
    ['w:val="Body"', 'w:val="Gone"', 'number out of range'],
    ['<w:commentReference w:id="0"/>', '<w:commentReference w:id="4"/>', 'number out of range'],
    ['<w:bookmarkEnd w:id="1"/>', '', 'missing element'],
    ['<w:tc><w:p/></w:tc>', '<w:tc/>', 'missing element'],
    ['<w:tblPr/><w:tblGrid/>', '<w:tblGrid/><w:tblPr/>', 'wrong order'],
    ['<w:ins w:id="5" w:author="A"/>', '<w:ins w:id="5" w:author="A"/><w:ins w:id="5" w:author="A"/>', 'same id'],
  ])('F09 finds what is wrong in a document: %s', (from, to, kind) => {
    expect(broken(document, 'word/document.xml', from, to)).toContain(kind)
  })
  it('F09 lets the previews of embedded files share an ID as PowerPoint writes them, and still finds two shapes with one [cap:SL-35]', () => {
    const preview = '<p:oleObj><p:embed/><p:pic><p:nvPicPr><p:cNvPr id="0" name=""/></p:nvPicPr></p:pic></p:oleObj>',
      frame = (id: number) =>
        `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="Object"/></p:nvGraphicFramePr>${preview}</p:graphicFrame>`,
      ids = (...frames: readonly number[]) =>
        checkShapeIds(readXml(`<p:spTree>${frames.map(frame).join('')}</p:spTree>`)).map((f) => f.kind)
    expect(ids(2, 3, 4)).toEqual([])
    expect(ids(2, 2)).toEqual(['same id'])
  })
  it('F03 says that a file is broken when it is nested without end', () => {
    expect(
      broken(document, 'word/document.xml', '<w:sectPr/>', `${'<w:p>'.repeat(5_000)}${'</w:p>'.repeat(5_000)}`),
    ).toContain('broken xml')
  })
})
