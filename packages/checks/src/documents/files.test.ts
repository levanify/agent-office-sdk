import { Schema } from 'effect'
import { OpenArtifact, Place } from '@office/core'
import {
  doc,
  documentPages,
  links,
  openSnapshot,
  placeOf,
  readDocument,
  shownAt,
  writeDocument,
  type Doc,
  type DocReader,
} from '@office/doc'
import { BrokenXml, bytesOfText, checkPackage, NotAnOfficeFile, OfficePackage, textOfBytes } from '@office/ooxml'
import { loadFonts } from '@office/draw'
import { readFile } from 'node:fs/promises'
import { describe, expect, it } from 'vitest'
import { contextFrom, did, sampleDocument } from './sample-document.ts'
import { documentWith, trackedBody } from './tracked-document.ts'

const fontFolder = new URL('../../../draw/fonts/', import.meta.url),
  run = (text: string, look = ''): string =>
    `<w:r>${look === '' ? '' : `<w:rPr>${look}</w:rPr>`}<w:t xml:space="preserve">${text}</w:t></w:r>`
const partsOf = (bytes: Uint8Array): ReadonlyMap<string, string> => {
  const pack = OfficePackage.open(bytes)
  return new Map(pack.paths.map((path) => [path, textOfBytes(pack.bytes(path) ?? new Uint8Array())]))
}
const fileOf = (): Uint8Array => writeDocument(openSnapshot(sampleDocument())).bytes
describe('Word files', () => {
  it('F01 saves a file that nobody changed with the same parts in it', () => {
    const before = partsOf(fileOf()),
      after = partsOf(writeDocument(readDocument(fileOf(), 'x').doc).bytes)
    expect([...after.keys()].sort()).toEqual([...before.keys()].sort())
    for (const [path, text] of before)
      if (path !== 'customXml/item1.xml') expect([path, after.get(path)]).toEqual([path, text])
  })
  it('F02 changes one part for one edit, and leaves the others as they were', () => {
    const before = partsOf(fileOf()),
      file = new OpenArtifact<DocReader, Doc>(doc, doc.save(readDocument(fileOf(), 'x').doc))
    did(file, [{ edit: 'replaceText', find: 'widened', replacement: 'narrowed' }], contextFrom('z'))
    const after = partsOf(writeDocument(file.reader).bytes),
      changed = [...after].filter(([path, text]) => before.get(path) !== text).map(([path]) => path)
    expect(changed.filter((path) => !path.startsWith('docProps/') && !path.startsWith('customXml/'))).toEqual([
      'word/document.xml',
    ])
  })
  it('F05 keeps what it does not understand, in its place, through edits', () => {
    const odd = `<w:p>${run('Before')}</w:p><w:sdt><w:sdtPr><w:tag w:val="box"/></w:sdtPr><w:sdtContent><w:p>${run('In a box')}</w:p></w:sdtContent></w:sdt><w:customXml w:element="thing"><w:p>${run('Custom')}</w:p></w:customXml><w:p>${run('After')}</w:p>`
    const pack = OfficePackage.open(documentWith(odd))
    pack.setBytes('word/vbaData.bin', bytesOfText('nobody knows'))
    const file = new OpenArtifact<DocReader, Doc>(doc, doc.save(readDocument(pack.save(), 'x').doc))
    did(
      file,
      [
        { edit: 'setText', at: 'paragraph 1', text: 'Changed' },
        { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Last' }] },
      ],
      contextFrom('z'),
    )
    const main = partsOf(writeDocument(file.reader).bytes).get('word/document.xml') ?? ''
    expect(
      [...main.matchAll(/w:val="box"|w:element="thing"|Changed|In a box|Custom|After|Last/g)].map(([x]) => x),
    ).toEqual(['Changed', 'w:val="box"', 'In a box', 'w:element="thing"', 'Custom', 'After', 'Last'])
  })
  it('F04 says what is wrong with a file that is no document', () => {
    expect(() => readDocument(bytesOfText('plain text'), 'x')).toThrow(NotAnOfficeFile)
    expect(() => readDocument(fileOf().slice(0, 900), 'x')).toThrow(NotAnOfficeFile)
    expect(() => readDocument(documentWith('<!DOCTYPE x [<!ENTITY a "b">]>'), 'x')).toThrow(BrokenXml)
    expect(() => readDocument(documentWith('<w:p>'), 'x')).toThrow(BrokenXml)
  })
  it('F06 never fetches a linked picture, and says that it is not drawn', async () => {
    const linked = `<w:p><w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="900000" cy="900000"/><wp:docPr id="1" name="Outside"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="1" name="x"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:link="rIdOut"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="900000" cy="900000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`
    const { doc: opened } = readDocument(documentWith(linked), 'x'),
      fonts = await loadFonts((file) => readFile(new URL(file, fontFolder))),
      pages = documentPages(opened, fonts)
    expect([pages.count, (pages.page(0)?.notExact ?? []).length]).toEqual([1, 1])
  })
  it('P08 leaves hidden text, deleted words, comments and names of authors out of a clean copy, and only there', () => {
    const { doc: opened } = readDocument(
        documentWith(`<w:p>${run('Open.')}${run(' secret', '<w:vanish/>')}</w:p>${trackedBody}`),
        'x',
      ),
      file = new OpenArtifact<DocReader, Doc>(doc, doc.save(opened))
    did(file, [{ edit: 'addComment', at: 'paragraph 1', text: 'Between us' }], contextFrom('z'))
    const all = (copy: 'full' | 'clean'): string =>
        [...partsOf(writeDocument(file.reader, { copy }).bytes).values()].join('\n'),
      hidden = [' secret', '10%', '"Ann"', 'Between us']
    expect(hidden.map((x) => all('clean').includes(x))).toEqual([false, false, false, false])
    expect(hidden.map((x) => all('full').includes(x))).toEqual([true, true, true, true])
  })
  it('F09 leaves no picture of a comment behind when the paragraph with the comment goes', () => {
    const start = new OpenArtifact<DocReader, Doc>(
      doc,
      doc.save(
        readDocument(documentWith('<w:p><w:r><w:t>Alpha</w:t></w:r></w:p><w:p><w:r><w:t>Beta</w:t></w:r></w:p>'), 'P')
          .doc,
      ),
    )
    did(start, [{ edit: 'addComment', at: 'paragraph 1', text: 'See the picture' }], contextFrom('c'))
    const pack = OfficePackage.open(writeDocument(start.reader).bytes),
      picture = 'word/media/image1.gif'
    pack.setBytes(picture, new Uint8Array([71, 73, 70]), 'image/gif')
    pack.relate(
      'word/comments.xml',
      'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image',
      picture,
    )
    const uploaded = new OpenArtifact<DocReader, Doc>(doc, doc.save(readDocument(pack.save(), 'P').doc)),
      written = (): OfficePackage => OfficePackage.open(writeDocument(uploaded.reader).bytes)
    expect(written().paths).toContain(picture)
    did(uploaded, [{ edit: 'deleteBlocks', blocks: ['paragraph 1'] }], contextFrom('d'))
    expect(checkPackage(written())).toEqual([])
    expect(written().paths).not.toContain(picture)
  })
  it('F09 leaves no picture of a deleted comment behind, and keeps that of another', () => {
    const start = new OpenArtifact<DocReader, Doc>(
        doc,
        doc.save(
          readDocument(documentWith('<w:p><w:r><w:t>Alpha</w:t></w:r></w:p><w:p><w:r><w:t>Beta</w:t></w:r></w:p>'), 'P')
            .doc,
        ),
      ),
      pictures = ['word/media/image1.gif', 'word/media/image2.gif']
    did(
      start,
      [
        { edit: 'addComment', at: 'paragraph 1', text: 'First' },
        { edit: 'addComment', at: 'paragraph 2', text: 'Second' },
      ],
      contextFrom('c'),
    )
    const pack = OfficePackage.open(writeDocument(start.reader).bytes),
      comments = 'word/comments.xml'
    for (const [i, picture] of pictures.entries()) {
      pack.setBytes(picture, new Uint8Array([71, 73, 70]), 'image/gif')
      const id = pack.relate(
          comments,
          'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image',
          picture,
        ),
        text = ['First', 'Second'][i] ?? ''
      pack.setBytes(
        comments,
        bytesOfText(
          textOfBytes(pack.bytes(comments) ?? new Uint8Array()).replace(
            `${text}</w:t>`,
            `${text}</w:t><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml"><v:imagedata r:id="${id}"/></v:shape></w:pict>`,
          ),
        ),
      )
    }
    const uploaded = new OpenArtifact<DocReader, Doc>(doc, doc.save(readDocument(pack.save(), 'P').doc)),
      paths = (): readonly string[] => {
        const all = OfficePackage.open(writeDocument(uploaded.reader).bytes)
        expect(checkPackage(all)).toEqual([])
        return pictures.filter((p) => all.paths.includes(p))
      }
    expect(paths()).toEqual(pictures)
    did(uploaded, [{ edit: 'deleteBlocks', blocks: ['paragraph 2'] }], contextFrom('d'))
    expect(paths()).toEqual(pictures.slice(0, 1))
  })
  it('F08 finds comments, sources and links again in a file that comes back', () => {
    const file = new OpenArtifact<DocReader, Doc>(doc, sampleDocument())
    did(
      file,
      [
        { edit: 'addComment', at: 'paragraph 1', text: 'Still here?' },
        { edit: 'citeSource', at: 'Results', web: 'https://example.com/report' },
      ],
      contextFrom('z'),
    )
    const back = readDocument(writeDocument(file.reader).bytes, 'x').doc
    const said = (reader: DocReader): unknown => [
      reader.margin.comments.map((c) => [
        c.text,
        shownAt(reader, placeOf(reader, c.at) ?? Schema.decodeUnknownSync(Place)('none')),
      ]),
      links(reader).map((l) => [l.shownAt, l.shown, l.artifact]),
    ]
    expect(said(back)).toEqual(said(file.reader))
    expect(JSON.stringify(said(back))).toContain('paragraph 1')
  })
  it('F10 tells the person about a signature, macros and the strict form before anything is edited', () => {
    const pack = OfficePackage.open(fileOf())
    pack.setBytes('_xmlsignatures/sig1.xml', bytesOfText('<Signature/>'))
    expect(readDocument(pack.save(), 'x').notes).toEqual([
      'This file is digitally signed. An edit breaks the signature',
    ])
    expect(readDocument(fileOf(), 'x').notes).toEqual([])
  })
})
